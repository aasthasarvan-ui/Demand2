/**
 * Generates the complete, production-ready GaadiDispatch V18 VBA Macro Suite
 * split cleanly into 8 modular VBA Modules (< 64 KB each) so Excel VBE never hits
 * the 64 KB single-module / clipboard paste buffer limit:
 *
 *  - Module 1 (GaadiDispatch_Mod1_Core): Setup_Demand_System + Core Workflows (Macros 1-4, 11)
 *  - Module 2 (GaadiDispatch_Mod2_Ops_V17): Archive Ops & V17 Power Macros (Macros 5-10, 12, 13-19)
 *  - Module 3 (GaadiDispatch_Mod3_Render): Matrix/Row-Wise Renderers, 287K Colour Engine & 7-Tab Ribbon
 *  - Module 4 (GaadiDispatch_Mod4_Engine): Shared Helpers, Archive Sync, Page Setup & Col AA / POS1717 Matcher
 *  - Module 5 (GaadiDispatch_Mod5_Matrix): Pre-Demand Preview + Mode Switcher + SAP T-Code Search [F9]
 *  - Module 6 (GaadiDispatch_Mod6_AppParity): Fast VBA Engine, Cancel Safety, 1-Line Express, Agency Short Check, Party Finder & Route FG Plan
 *  - Module 7 (GaadiDispatch_Mod7_DittoShell): 100% Web-App Ditto Sidebar (22 Sheets + Desk Mode + Utilities), Date Bar, Drafts & Child Nav
 *  - Module 8 (GaadiDispatch_Mod8_Tools): Global Search [Ctrl+K], F4 Popup, WhatsApp Parser, Bulk Truck Pad, Audit, EOD Wizard, Challan Print & PIN
 *
 * All helper Subs/Functions are Public so all 8 modules compile and call each other seamlessly.
 * All text uses pure ASCII so both `File -> Import File (.bas)` and `Insert -> Module + Paste` succeed.
 */

import { buildFullWorkbookExcelBuffer, FullWorkbookExportParams } from './excelIO';
import { createZipArchiveBlob } from './simpleZip';

export type SplitVbaModuleId =
  | 'mod1'
  | 'mod2'
  | 'mod3'
  | 'mod4'
  | 'mod5'
  | 'mod6'
  | 'mod7'
  | 'mod8';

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
  mod5: SplitVbaModule;
  mod6: SplitVbaModule;
  mod7: SplitVbaModule;
  mod8: SplitVbaModule;
  modules: [
    SplitVbaModule,
    SplitVbaModule,
    SplitVbaModule,
    SplitVbaModule,
    SplitVbaModule,
    SplitVbaModule,
    SplitVbaModule,
    SplitVbaModule,
  ];
}

const BASE_V16_VBA_URL = '/assets/aistudio/Paste_November_29__2026_-_9_58PM_0bdf22ab';

const V18_SETUP_DEMAND_SYSTEM_FULL = `Sub Setup_Demand_System()
    Dim wb As Workbook, wsIn As Worksheet
    Dim keepVeh As String, keepParties As String, keepRoute As String, keepCh As String, keepPos As String, keepMode As String
    Dim keepExpr As String, keepDate As String, keepAfter As String
    Dim keepDesk As String, keepTabPg As String, keepFirm As String, keepSlot As String, keepPin As String, keepRole As String
    Dim deckLeft As Double, deckWidth As Double, btnW As Double, btnH As Double, gapX As Double
    Dim rowTop As Double, cIdx As Long, rIdx As Long, bIdx As Long
    Dim r As Long, hasPreL As Boolean, hasPreI5 As Boolean, hasPreI3 As Boolean

    Set wb = ThisWorkbook
    Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input")
    If wb.Sheets(1).Name <> wsIn.Name Then wsIn.Move Before:=wb.Sheets(1)
    Call ResetVbaUiCachesV18

    ' Preserve already-entered values (supports F13:F17, F25:F26, previous C13:C17, C11:C15, or B1:B3)
    keepVeh = Trim(CStr(wsIn.Range("F13").Value))
    keepParties = Trim(CStr(wsIn.Range("F14").Value))
    keepRoute = Trim(CStr(wsIn.Range("F15").Value))
    keepCh = Trim(CStr(wsIn.Range("F16").Value))
    keepPos = Trim(CStr(wsIn.Range("F17").Value))
    keepExpr = Trim(CStr(wsIn.Range("F25").Value))
    keepDate = Trim(CStr(wsIn.Range("F26").Value))
    keepAfter = UCase(Trim(CStr(wsIn.Range("A31").Value)))
    keepDesk = UCase(Trim(CStr(wsIn.Range("A32").Value)))
    keepTabPg = Trim(CStr(wsIn.Range("A33").Value))
    keepFirm = Trim(CStr(wsIn.Range("A34").Value))
    keepSlot = Trim(CStr(wsIn.Range("A35").Value))
    keepPin = Trim(CStr(wsIn.Range("A39").Value))
    keepRole = Trim(CStr(wsIn.Range("A40").Value))
    If keepVeh = "" And InStr(1, UCase(CStr(wsIn.Range("B13").Value)), "GAADI") > 0 Then
        keepVeh = Trim(CStr(wsIn.Range("C13").Value))
        keepParties = Trim(CStr(wsIn.Range("C14").Value))
        keepRoute = Trim(CStr(wsIn.Range("C15").Value))
        keepCh = Trim(CStr(wsIn.Range("C16").Value))
        keepPos = Trim(CStr(wsIn.Range("C17").Value))
    End If
    If keepVeh = "" And InStr(1, UCase(CStr(wsIn.Range("B11").Value)), "GAADI") > 0 Then
        keepVeh = Trim(CStr(wsIn.Range("C11").Value))
        keepParties = Trim(CStr(wsIn.Range("C12").Value))
        keepRoute = Trim(CStr(wsIn.Range("C13").Value))
        keepCh = Trim(CStr(wsIn.Range("C14").Value))
        keepPos = Trim(CStr(wsIn.Range("C15").Value))
    End If
    If keepVeh = "" And InStr(1, UCase(CStr(wsIn.Range("A1").Value)), "GAADI") > 0 Then
        keepVeh = Trim(CStr(wsIn.Range("B1").Value))
        keepParties = Trim(CStr(wsIn.Range("B2").Value))
        keepRoute = Trim(CStr(wsIn.Range("B3").Value))
    End If
    If keepCh = "" Then keepCh = "STANDARD"
    keepMode = UCase(Trim(CStr(wsIn.Range("A30").Value)))
    If keepMode <> "EXCEL" And keepMode <> "SAP" Then keepMode = "STANDARD"
    If keepAfter <> "STAY_DRAFT" Then keepAfter = "OPEN_DEMAND"
    If keepDesk <> "GODOWN" And keepDesk <> "GATE" Then keepDesk = "BILLING"
    If keepTabPg <> "2" Then keepTabPg = "1"
    If keepFirm = "" Then keepFirm = "PNPL"
    If keepSlot = "" Then keepSlot = "1"
    If keepRole = "" Then keepRole = "FULL_ADMIN"

    DeleteAllButtonsV16 wsIn

    ' Migrate older Right-Card tables cleanly to L5:R...
    hasPreL = (InStr(1, UCase(CStr(wsIn.Range("L5").Value)), "PRE-DEMAND") > 0)
    hasPreI5 = (InStr(1, UCase(CStr(wsIn.Range("I5").Value)), "PRE-DEMAND") > 0)
    hasPreI3 = (InStr(1, UCase(CStr(wsIn.Range("I3").Value)), "PRE-DEMAND") > 0)
    On Error Resume Next
    If Not hasPreL Then
        If hasPreI5 Then
            wsIn.Range("I5:O200").Cut Destination:=wsIn.Range("L5")
        ElseIf hasPreI3 Then
            wsIn.Range("I3:O200").Cut Destination:=wsIn.Range("L5")
        End If
    End If
    wsIn.Columns("A:R").Hidden = False
    wsIn.Range("A1:K4").UnMerge
    wsIn.Range("D5:J28").UnMerge
    wsIn.Range("A1:K28").Clear
    wsIn.Range("A29:C35").Clear
    wsIn.Range("D1:R4").Clear
    On Error GoTo 0

    ' Paint clean SaaS Workspace Background (#F8FAFC) + Dark Navy Sidebar (A1:B120)
    wsIn.Range("D1:Z120").Interior.Color = RGB(248, 250, 252)
    wsIn.Range("A1:B120").Interior.Color = RGB(15, 23, 42)
    wsIn.Range("C1:C120").Interior.Color = RGB(248, 250, 252)
    wsIn.Range("A30").Value = keepMode: wsIn.Range("A31").Value = keepAfter
    wsIn.Range("A32").Value = keepDesk: wsIn.Range("A33").Value = keepTabPg
    wsIn.Range("A34").Value = keepFirm: wsIn.Range("A35").Value = keepSlot
    wsIn.Range("A39").Value = keepPin: wsIn.Range("A40").Value = keepRole
    wsIn.Range("A30:B42").Font.Color = RGB(15, 23, 42)

    ' 18-column App Shell geometry (A:B Wide Ditto Sidebar | C Spacer | D:J Left Card | K Gutter | L:R Right Card)
    wsIn.Columns("A").ColumnWidth = 2.8: wsIn.Columns("B").ColumnWidth = 27.5: wsIn.Columns("C").ColumnWidth = 1.6
    wsIn.Columns("D").ColumnWidth = 6: wsIn.Columns("E").ColumnWidth = 23.5: wsIn.Columns("F").ColumnWidth = 15
    wsIn.Columns("G").ColumnWidth = 15: wsIn.Columns("H").ColumnWidth = 15: wsIn.Columns("I").ColumnWidth = 15
    wsIn.Columns("J").ColumnWidth = 17.5: wsIn.Columns("K").ColumnWidth = 2.2: wsIn.Columns("L").ColumnWidth = 7.5
    wsIn.Columns("M").ColumnWidth = 13: wsIn.Columns("N").ColumnWidth = 28: wsIn.Columns("O").ColumnWidth = 14.5
    wsIn.Columns("P").ColumnWidth = 14.5: wsIn.Columns("Q").ColumnWidth = 31: wsIn.Columns("R").ColumnWidth = 22

    ' ROW 3: Live KPI Strip (D3:R3)
    wsIn.Rows(3).RowHeight = 22
    wsIn.Range("D3:E3").Merge
    wsIn.Range("D3").Value = "Quick Input  |  Live Workbook"
    wsIn.Range("F3").Value = "SAP Open:"
    wsIn.Range("G3").Formula = "=IFERROR(SUM(INDEX(Cleaned_Data!$A:$CZ,0,MATCH(""Open Quantity"",Cleaned_Data!$1:$1,0))),0)"
    wsIn.Range("H3").Value = "Planned:"
    wsIn.Range("I3").Formula = "=IFERROR(SUM(Demand_Archive!K:K),0)"
    wsIn.Range("J3").Formula = "=MAX(0,G3-I3)"
    wsIn.Range("J3").NumberFormat = """Rem: ""#,##0"
    wsIn.Range("L3").Value = "FG:"
    wsIn.Range("M3").Formula = "=IFERROR(SUM(FG_Stock_Master!C2:C500),0)"
    wsIn.Range("N3").Value = "Prod Gap:"
    wsIn.Range("O3").Formula = "=IFERROR(SUMIFS(Order_Production_Plan!J3:J500,Order_Production_Plan!A3:A500,""<>TOTAL"",Order_Production_Plan!C3:C500,""<>TOTAL PRODUCTION PLAN""),0)"
    wsIn.Range("P3").Value = "Freight (Rs):"
    wsIn.Range("Q3").Formula = "=IFERROR(SUMIF(Freight_Settlement_Ledger!A3:A1000,"">0"",INDEX(Freight_Settlement_Ledger!A3:AA1000,0,MATCH(""Net Payable (Rs)"",Freight_Settlement_Ledger!$2:$2,0))),0)"
    wsIn.Range("R3").Value = "Standard App | F8 Mode | F9 T-Code"
    With wsIn.Range("D3:R3")
        .Interior.Color = RGB(248, 250, 252)
        .Font.Name = "Calibri": .Font.Size = 9.5: .VerticalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlContinuous: .Borders(xlEdgeBottom).Color = RGB(226, 232, 240)
    End With
    wsIn.Range("G3,I3,M3,O3,Q3").NumberFormat = "#,##0"
    wsIn.Range("D3,G3,I3,J3,M3,O3,Q3,R3").Font.Bold = True
    wsIn.Range("D3").Font.Color = RGB(55, 48, 163)
    wsIn.Range("G3,I3,M3").Font.Color = RGB(15, 23, 42)
    wsIn.Range("J3").Font.Color = RGB(15, 118, 110)
    wsIn.Range("O3").Font.Color = RGB(180, 83, 9)
    wsIn.Range("Q3").Font.Color = RGB(55, 48, 163)
    wsIn.Range("R3").Font.Color = RGB(37, 99, 235)
    wsIn.Range("R3").HorizontalAlignment = xlCenter

    ' ROW 4: Date Workspace + Draft Slots Bar (D4:R4) - populated with interactive buttons in DittoShell
    wsIn.Rows(4).RowHeight = 26

    ' ROW 5: Left Card Title (D5:J5)
    wsIn.Rows(5).RowHeight = 28
    wsIn.Range("D5:J5").Merge
    wsIn.Range("D5").Value = "Quick Input - Typed Sequence Demand"
    wsIn.Range("D5").Font.Name = "Calibri": wsIn.Range("D5").Font.Size = 12: wsIn.Range("D5").Font.Bold = True
    wsIn.Range("D5").HorizontalAlignment = xlLeft: wsIn.Range("D5").VerticalAlignment = xlCenter: wsIn.Range("D5").IndentLevel = 1

    ' ROWS 6-10: Action Deck White Card Interior (D6:J10) -> 25 Colorful App Pills
    For r = 6 To 10
        wsIn.Rows(r).RowHeight = 25
    Next r
    wsIn.Range("D6:J10").Interior.Color = RGB(255, 255, 255)

    Dim specs(0 To 24) As String
    specs(0) = "Run_Demand_In_Typed_Sequence|1. Generate Demand|217346|145331|FFFFFF"
    specs(1) = "Save_Current_Demand_Record|2. Save Edited Demand|ECFDF5|10B981|065F46"
    specs(2) = "Preview_Saved_Demand|3. Preview Demand|FEF3C7|F59E0B|92400E"
    specs(3) = "Export_SAP_Punch_List|4. SAP Punch List|EFF6FF|3B82F6|1E40AF"
    specs(4) = "Apply_All_Logic_And_Sync_Everything|12. Apply All & Sync|145331|064E3B|FFFFFF"
    specs(5) = "Run_SAP_VL06O_Reconciliation|23. SAP VL06O Reco|EFF6FF|3B82F6|1E40AF"
    specs(6) = "Import_Pending_Order_File|11. Import Pending|F0FDFA|0D9488|115E59"
    specs(7) = "Sync_Master_Lookup_To_Cleaned|25. Master Sync|ECFDF5|10B981|065F46"
    specs(8) = "Build_Route_Wise_FG_Plans|20. Route FG Plan|E0F2FE|0284C7|075985"
    specs(9) = "Build_Pending_Summary_And_Prod_Plan|21. Pending & Prod Plan|EEF2FF|6366F1|3730A3"
    specs(10) = "Build_Row_Wise_Demand_Sheet|13. Row-Wise Sheet|CCFBF1|0D9488|115E59"
    specs(11) = "Add_Party_To_Current_Demand|14. Add Party|ECFDF5|10B981|065F46"
    specs(12) = "Change_Vehicle_No_Current_Demand|15. Change Gaadi No|FEF3C7|F59E0B|92400E"
    specs(13) = "Split_Selected_Rows_To_New_Truck|17. Split to Truck|EEF2FF|6366F1|3730A3"
    specs(14) = "Add_Manual_Demand_Line|19. Manual / POS Add|4338CA|312E81|FFFFFF"
    specs(15) = "Build_Freight_And_MIS_Report|22. Freight & MIS|D1FAE5|059669|065F46"
    specs(16) = "Mark_SAP_OBD_Punched|9. Mark SAP OBD|DBEAFE|2563EB|1E3A8A"
    specs(17) = "Deduct_Archived_From_Cleaned|6. Deduct Archived|F1F5F9|64748B|334155"
    specs(18) = "Check_Remaining_Open_Balance|10. Rem Balance|F8FAFC|94A3B8|1E293B"
    specs(19) = "Backup_Demand_Archive|5. Backup Archive|FEF9C3|CA8A04|713F12"
    specs(20) = "Quick_Grid_AutoFit_And_Flex|24. Grid Auto-Fit|F0FDFA|14B8A6|0F766E"
    specs(21) = "Delete_Selected_Row_Or_Column_And_Sync|16. Del Row / Col|FFF1F2|FB7185|9F1239"
    specs(22) = "Delete_Demand_And_Sync|7. Delete Demand|FFE4E6|F43F5E|9F1239"
    specs(23) = "Daily_Summary_And_Clear|8. Daily Summary|F1F5F9|64748B|1E293B"
    specs(24) = "Start_New_Day_With_Auto_Backup|18. Start New Day|BE123C|881337|FFFFFF"

    deckLeft = wsIn.Range("D6").Left + 6
    deckWidth = wsIn.Range("D6:J6").Width - 12
    gapX = 5: btnW = (deckWidth - 4 * gapX) / 5: btnH = 20: bIdx = 0
    For rIdx = 0 To 4
        rowTop = wsIn.Rows(6 + rIdx).Top + 2.5
        For cIdx = 0 To 4
            AddDeckSpecBtnV18 wsIn, specs(bIdx), deckLeft + cIdx * (btnW + gapX), rowTop, btnW, btnH
            bIdx = bIdx + 1
        Next cIdx
    Next rIdx

    ' ROW 11: Live Demand Summary Bar (D11:J11)
    wsIn.Rows(11).RowHeight = 22
    wsIn.Range("D11:E11").Merge: wsIn.Range("D11").Value = "Live Demand Total:": wsIn.Range("D11").IndentLevel = 1
    wsIn.Range("F11:G11").Merge: wsIn.Range("F11").Formula = "=IFERROR(SUM(Demand_Archive!K:K),0)"
    wsIn.Range("F11").NumberFormat = """Planned: ""#,##0"" Bags"""
    wsIn.Range("H11:I11").Merge: wsIn.Range("H11").Formula = "=IFERROR(ROUND(SUM(Demand_Archive!K:K)*50/1000,2),0)"
    wsIn.Range("H11").NumberFormat = """Load: ""0.00"" MT"""
    wsIn.Range("J11").Formula = "=IFERROR(MAX(0,COUNTA(Cleaned_Data!A:A)-1),0)"
    wsIn.Range("J11").NumberFormat = "#,##0"" Open"""
    With wsIn.Range("D11:J11")
        .Interior.Color = RGB(248, 250, 252): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True: .VerticalAlignment = xlCenter
    End With
    wsIn.Range("J11").HorizontalAlignment = xlRight: wsIn.Range("J11").Font.Color = RGB(5, 150, 105)

    ' ROW 12: Form Table Header (D12:J12)
    wsIn.Rows(12).RowHeight = 22
    wsIn.Range("D12").Value = "#": wsIn.Range("E12").Value = "Sheet Field"
    wsIn.Range("F12:I12").Merge: wsIn.Range("F12").Value = "Active Entry Cell & Smart Helpers": wsIn.Range("J12").Value = "Cell / Key"
    With wsIn.Range("D12:J12")
        .Interior.Color = RGB(241, 245, 249): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(51, 65, 85)
        .VerticalAlignment = xlCenter: .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(203, 213, 225)
    End With
    wsIn.Range("D12,J12").HorizontalAlignment = xlCenter

    ' ROWS 13-18: Entry Form (F13 = Gaadi No, F14 = Parties/DR Order, F15 = Route Filter)
    Dim fLabels(1 To 6) As String, fKeys(1 To 6) As String, fHeights(1 To 6) As Double
    fLabels(1) = "GAADI NO":             fKeys(1) = "F13 - Enter":        fHeights(1) = 27
    fLabels(2) = "PARTIES / DR ORDER":   fKeys(2) = "F14 - Space/Comma":  fHeights(2) = 44
    fLabels(3) = "ROUTE FILTER":         fKeys(3) = "F15 - Optional":     fHeights(3) = 23
    fLabels(4) = "DISPATCH CHANNEL":     fKeys(4) = "F16 - Std/POS/OM":   fHeights(4) = 22
    fLabels(5) = "POS CODE / FREIGHT":   fKeys(5) = "F17 - POS / Rs":     fHeights(5) = 22
    fLabels(6) = "TRANSPORTER (AUTO)":   fKeys(6) = "F18 - Auto":         fHeights(6) = 22

    For rIdx = 1 To 6
        r = 12 + rIdx
        wsIn.Rows(r).RowHeight = fHeights(rIdx)
        wsIn.Cells(r, 4).Value = rIdx: wsIn.Cells(r, 4).HorizontalAlignment = xlCenter
        wsIn.Cells(r, 4).Interior.Color = RGB(248, 250, 252): wsIn.Cells(r, 4).Font.Color = RGB(100, 116, 139)

        wsIn.Cells(r, 5).Value = fLabels(rIdx): wsIn.Cells(r, 5).Font.Bold = True
        wsIn.Cells(r, 5).Interior.Color = IIf(rIdx <= 2, RGB(238, 242, 255), RGB(248, 250, 252))
        wsIn.Cells(r, 5).Font.Color = IIf(rIdx <= 2, RGB(55, 48, 163), RGB(30, 41, 59))

        wsIn.Range(wsIn.Cells(r, 6), wsIn.Cells(r, 9)).Merge
        With wsIn.Cells(r, 6)
            .NumberFormat = "@": .Font.Name = "Calibri": .Font.Size = 10.5: .Font.Bold = (rIdx <= 2)
            .Font.Color = RGB(15, 23, 42): .WrapText = True: .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
            If rIdx = 6 Then
                .Interior.Color = RGB(241, 245, 249)
                .Formula = "=IFERROR(INDEX(Vehicle_Master!C:C,MATCH(F13,Vehicle_Master!B:B,0)),"""")"
            Else
                .Interior.Color = RGB(255, 255, 255)
            End If
        End With

        wsIn.Cells(r, 10).Value = fKeys(rIdx): wsIn.Cells(r, 10).HorizontalAlignment = xlCenter
        wsIn.Cells(r, 10).Interior.Color = RGB(248, 250, 252): wsIn.Cells(r, 10).Font.Name = "Consolas"
        wsIn.Cells(r, 10).Font.Size = 8.5: wsIn.Cells(r, 10).Font.Color = RGB(71, 85, 105)
        With wsIn.Range(wsIn.Cells(r, 4), wsIn.Cells(r, 10))
            .VerticalAlignment = xlCenter: .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(226, 232, 240)
        End With
    Next rIdx

    wsIn.Range("F13").Value = keepVeh: wsIn.Range("F14").Value = keepParties: wsIn.Range("F15").Value = keepRoute
    wsIn.Range("F16").Value = keepCh: wsIn.Range("F17").Value = keepPos

    wsIn.Rows(19).RowHeight = 8

    ' ROWS 20-24: Live KPI Dashboard (D20:J24)
    wsIn.Rows(20).RowHeight = 22
    wsIn.Range("D20:J20").Merge
    wsIn.Range("D20").Value = "LIVE DISPATCH & PRODUCTION FORMULA DASHBOARD"
    wsIn.Range("D20").Font.Name = "Calibri": wsIn.Range("D20").Font.Size = 10: wsIn.Range("D20").Font.Bold = True
    wsIn.Range("D20").Font.Color = RGB(255, 255, 255): wsIn.Range("D20").HorizontalAlignment = xlLeft: wsIn.Range("D20").VerticalAlignment = xlCenter: wsIn.Range("D20").IndentLevel = 1

    For r = 21 To 24
        wsIn.Rows(r).RowHeight = 22
        wsIn.Range(wsIn.Cells(r, 4), wsIn.Cells(r, 5)).Merge
        wsIn.Range(wsIn.Cells(r, 6), wsIn.Cells(r, 7)).Merge
        wsIn.Range(wsIn.Cells(r, 8), wsIn.Cells(r, 9)).Merge
    Next r
    wsIn.Range("D21").Value = "SAP Open Qty":       wsIn.Range("F21").Formula = "=IFERROR(SUM(INDEX(Cleaned_Data!$A:$CZ,0,MATCH(""Open Quantity"",Cleaned_Data!$1:$1,0))),0)"
    wsIn.Range("H21").Value = "Ready FG Stock":     wsIn.Range("J21").Formula = "=IFERROR(SUM(FG_Stock_Master!C2:C500),0)"
    wsIn.Range("D22").Value = "Archived Planned":   wsIn.Range("F22").Formula = "=IFERROR(SUM(Demand_Archive!K:K),0)"
    wsIn.Range("H22").Value = "Net Prod Gap":       wsIn.Range("J22").Formula = "=IFERROR(SUMIFS(Order_Production_Plan!J3:J500,Order_Production_Plan!A3:A500,""<>TOTAL"",Order_Production_Plan!C3:C500,""<>TOTAL PRODUCTION PLAN""),0)"
    wsIn.Range("D23").Value = "Unplanned Balance":  wsIn.Range("F23").Formula = "=MAX(0,F21-F22)"
    wsIn.Range("H23").Value = "Net Freight (Rs)":   wsIn.Range("J23").Formula = "=IFERROR(SUMIF(Freight_Settlement_Ledger!A3:A1000,"">0"",INDEX(Freight_Settlement_Ledger!A3:AA1000,0,MATCH(""Net Payable (Rs)"",Freight_Settlement_Ledger!$2:$2,0))),0)"
    wsIn.Range("D24").Value = "Pending Order Lines": wsIn.Range("F24").Formula = "=IFERROR(MAX(0,COUNTA(Cleaned_Data!A:A)-1),0)"
    wsIn.Range("H24").Value = "Archived Lines":     wsIn.Range("J24").Formula = "=IFERROR(MAX(0,COUNTA(Demand_Archive!A:A)-1),0)"

    With wsIn.Range("D21:E24,H21:I24")
        .Interior.Color = RGB(241, 245, 249): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(51, 65, 85): .IndentLevel = 1: .VerticalAlignment = xlCenter
    End With
    With wsIn.Range("F21:G24,J21:J24")
        .Interior.Color = RGB(255, 255, 255): .Font.Name = "Calibri": .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(15, 23, 42): .NumberFormat = "#,##0": .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter
    End With

    ' ROWS 25-27: App-Parity Express Strip + Backdate Demand Date + Quick Utility Buttons
    wsIn.Rows(25).RowHeight = 23: wsIn.Rows(26).RowHeight = 22: wsIn.Rows(27).RowHeight = 25
    wsIn.Range("D25:E25").Merge: wsIn.Range("D25").Value = "1-Line Express [Ctrl+E]"
    wsIn.Range("F25:I25").Merge: wsIn.Range("F25").NumberFormat = "@": wsIn.Range("F25").Value = keepExpr
    wsIn.Range("J25").Value = IIf(keepAfter = "STAY_DRAFT", "After: Stay", "After: Demand")
    wsIn.Range("D26:E26").Merge: wsIn.Range("D26").Value = "Demand Date (dd.mm.yyyy)"
    wsIn.Range("F26:I26").Merge: wsIn.Range("F26").NumberFormat = "@": wsIn.Range("F26").Value = keepDate
    wsIn.Range("J26").Value = "Blank = Today"
    With wsIn.Range("D25:E26")
        .Interior.Color = RGB(238, 242, 255): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(55, 48, 163): .IndentLevel = 1: .VerticalAlignment = xlCenter
    End With
    With wsIn.Range("F25:I26")
        .Interior.Color = RGB(255, 255, 255): .Font.Name = "Calibri": .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(15, 23, 42): .VerticalAlignment = xlCenter
    End With
    With wsIn.Range("J25:J26")
        .Interior.Color = RGB(248, 250, 252): .Font.Name = "Consolas": .Font.Size = 8.5: .Font.Bold = True: .Font.Color = RGB(30, 64, 175): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
    End With
    wsIn.Range("D25:J26").Borders.LineStyle = xlContinuous: wsIn.Range("D25:J26").Borders.Color = RGB(203, 213, 225)
    wsIn.Range("D27:J28").Interior.Color = RGB(255, 255, 255)
    wsIn.Rows(28).RowHeight = 25
    Dim apSpecs(0 To 5) As String
    apSpecs(0) = "Express_One_Line_Entry_V18|1-Line Express|4338CA|312E81|FFFFFF"
    apSpecs(1) = "Smart_Party_Finder_And_Append_V18|Party Finder|ECFDF5|10B981|065F46"
    apSpecs(2) = "Check_Agency_Wise_Short_Variants_V18|Short Check|FFF1F2|FB7185|9F1239"
    apSpecs(3) = "Pick_Vehicle_Or_Gate_Hold_V18|Truck / HOLD|EFF6FF|3B82F6|1E40AF"
    apSpecs(4) = "Toggle_After_Create_View_V18|Open/Stay Mode|EEF2FF|6366F1|3730A3"
    apSpecs(5) = "Clear_Quick_Input_Fast_V18|Clear Form|F1F5F9|64748B|334155"
    deckLeft = wsIn.Range("D27").Left + 4
    btnW = (wsIn.Range("D27:J27").Width - 8 - 5 * 4) / 6
    rowTop = wsIn.Rows(27).Top + 2.5
    For cIdx = 0 To 5
        AddDeckSpecBtnV18 wsIn, apSpecs(cIdx), deckLeft + cIdx * (btnW + 4), rowTop, btnW, 20
    Next cIdx

    Dim apSpecs2(0 To 5) As String
    apSpecs2(0) = "Paste_WhatsApp_To_QuickInput_V18|WhatsApp [Alt+W]|ECFDF5|059669|065F46"
    apSpecs2(1) = "Bulk_Multi_Truck_Batch_V18|Bulk 40-50 Trucks|EEF2FF|6366F1|3730A3"
    apSpecs2(2) = "Find_Skipped_Open_Orders_V18|Skipped Orders|FFF7ED|F97316|9A3412"
    apSpecs2(3) = "Peek_Date_Backup_Workspace_V18|Peek Date Backup|FEF3C7|F59E0B|92400E"
    apSpecs2(4) = "Setup_Freight_On_QuickInput_V18|Freight Setup|F0FDFA|0D9488|115E59"
    apSpecs2(5) = "Print_Delivery_Challan_V18|Challan Print|EFF6FF|2563EB|1E40AF"
    rowTop = wsIn.Rows(28).Top + 2.5
    For cIdx = 0 To 5
        AddDeckSpecBtnV18 wsIn, apSpecs2(cIdx), deckLeft + cIdx * (btnW + 4), rowTop, btnW, 20
    Next cIdx

    ' RIGHT CARD (L5:R7): Create Pre-Demand Header if missing (never wipes preview rows!)
    If InStr(1, UCase(CStr(wsIn.Range("L5").Value)), "PRE-DEMAND") = 0 Then
        wsIn.Range("L5:R5").Merge
        wsIn.Range("L5").Value = "Pre-Demand Agency & SKU Table - Live Workbook Preview"
        wsIn.Range("L5").Font.Name = "Calibri": wsIn.Range("L5").Font.Size = 11.5: wsIn.Range("L5").Font.Bold = True
        wsIn.Range("L5").HorizontalAlignment = xlLeft: wsIn.Range("L5").VerticalAlignment = xlCenter: wsIn.Range("L5").IndentLevel = 1
        wsIn.Range("L6").Value = "Gaadi:": wsIn.Range("M6").Formula = "=IF(F13="""",""UNASSIGNED"",F13)"
        wsIn.Range("N6").Value = "Preview Bags:": wsIn.Range("O6").Formula = "=IFERROR(SUM(R8:R500),0)"
        wsIn.Range("P6").Value = "Load MT:": wsIn.Range("Q6").Formula = "=IFERROR(ROUND(O6*50/1000,2),0)"
        wsIn.Range("R6").Value = "Live Preview"
        wsIn.Range("L6:R6").Interior.Color = RGB(248, 250, 252): wsIn.Range("L6:R6").Borders.LineStyle = xlContinuous
        wsIn.Range("L7:R7").Value = Array("SR", "DR Code", "Party Name", "Route", "Material Code", "Product Description", "Qty (Bags)")
        wsIn.Range("L7:R7").Font.Name = "Calibri": wsIn.Range("L7:R7").Font.Size = 10: wsIn.Range("L7:R7").Font.Bold = True: wsIn.Range("L7:R7").Borders.LineStyle = xlContinuous
    End If

    ApplyPrintFitLandscapeNoColorV16 wsIn
    wsIn.Activate
    Call Render_Standard_ShellV18(wsIn)
    Call Attach_PreDemand_Matrix_BtnV18(wsIn)
    Call Switch_App_View_ModeV18(keepMode)
    Call FitSheetForCurrentScreenV18(wsIn)
    On Error Resume Next
    wsIn.Range("F13").Select
    On Error GoTo 0
End Sub`;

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
    Dim dtNow As Date, addCan As Boolean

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

    Dim prevCalc As Long
    rawAdd = Trim(SafeInputBoxV18("Active Gaadi (" & vehNo & " / " & colorCode & ") me kaun si Agency / DR / POS / SO add karni hai?" & vbCrLf & "Space ya comma se alag likhein (e.g. 815 205 POS1717):", "14. Add Party to Active Truck", "", addCan))
    If addCan Or rawAdd = "" Then Exit Sub

    Set tokens = TokenizeInSequenceV16(rawAdd)
    If tokens.Count = 0 Then Exit Sub

    Call BeginFastVbaV18(prevCalc)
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
        Call EndFastVbaV18(prevCalc)
        MsgBox "Entered AG / DR / POS / SO ke liye koi unplanned remaining qty nahi mili.", vbInformation, "Add Party"
        Exit Sub
    End If

    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)
    Call ReloadSingleDemandIntoViewV17(wb, wsArch, demandId)
    Call EndFastVbaV18(prevCalc)
    MsgBox addedCount & " material line(s) " & vehNo & " (" & colorCode & ") me add karke sabhi sheets sync kar di gayi hain!", vbInformation, "Party Added"
    Exit Sub

ErrAdd:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Add Party error: " & Err.Description, vbCritical, "Error"
End Sub

' 15. CHANGE VEHICLE / GAADI NUMBER ON ACTIVE DEMAND & SYNC ALL SHEETS
Public Sub Change_Vehicle_No_Current_Demand()
    Dim wb As Workbook, wsView As Worksheet, wsArch As Worksheet
    Dim demandId As String, oldVeh As String, newVeh As String
    Dim lastR As Long, r As Long, hits As Long, vehCan As Boolean, prevCalc As Long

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

    newVeh = UCase(Trim(SafeInputBoxV18("Demand ID: " & demandId & vbCrLf & "Current Gaadi No: " & oldVeh & vbCrLf & vbCrLf & "Naya Gaadi Number likhein:", "15. Change Gaadi No", oldVeh, vehCan)))
    If vehCan Or newVeh = "" Or newVeh = oldVeh Then Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrVeh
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
    Call EndFastVbaV18(prevCalc)
    MsgBox "Gaadi No " & oldVeh & " -> " & newVeh & " (" & hits & " archive lines) update aur sabhi sheets sync ho gayi hain!", vbInformation, "Gaadi Updated"
    Exit Sub
ErrVeh:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Change Gaadi error: " & Err.Description, vbExclamation, "Error"
End Sub

' 16. DELETE SELECTED ROW OR PRODUCT COLUMN IN DEMAND_VIEW & AUTO-SYNC
Public Sub Delete_Selected_Row_Or_Column_And_Sync()
    Dim wb As Workbook, wsView As Worksheet
    Dim totalCol As Long, lastRow As Long, actR As Long, actC As Long
    Dim ans As VbMsgBoxResult, prevCalc As Long

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Then Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    If ActiveSheet.Name <> "Demand_View" Or TypeName(Selection) <> "Range" Or ActiveCell Is Nothing Then
        wsView.Activate
        MsgBox "Demand_View me jis Row ya Product Column ko delete karna hai uske kisi cell par click karein, phir dobara ye button dabaiye.", vbInformation, "Select Cell First"
        Exit Sub
    End If

    totalCol = FindTotalColV16(wsView)
    lastRow = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row
    actR = ActiveCell.Row
    actC = ActiveCell.Column

    On Error GoTo ErrDelRC
    If actC >= 8 And actC < totalCol And actR <= 4 Then
        ans = MsgBox("Product Column '" & wsView.Cells(4, actC).Value & "' (" & wsView.Cells(3, actC).Value & ") ko puri demand se DELETE karke Archive sync karein?", vbYesNo + vbQuestion, "Delete Product Column")
        If ans <> vbYes Then Exit Sub
        Call BeginFastVbaV18(prevCalc)
        wsView.Columns(actC).Delete
        Call Save_Current_Demand_Record
        Call EndFastVbaV18(prevCalc)
    ElseIf actR >= 5 And actR < lastRow Then
        ans = MsgBox("Row " & actR & " (" & wsView.Cells(actR, 7).Value & " / SO " & wsView.Cells(actR, 6).Value & ") ko DELETE karke Archive sync karein?", vbYesNo + vbQuestion, "Delete Party Row")
        If ans <> vbYes Then Exit Sub
        Call BeginFastVbaV18(prevCalc)
        wsView.Rows(actR).Delete
        Call Save_Current_Demand_Record
        Call EndFastVbaV18(prevCalc)
    Else
        MsgBox "Party Row delete karne ke liye data row (Row 5 se TOTAL ke upar) par click karein, ya Product Column delete karne ke liye Material header (Row 3-4) par click karein.", vbInformation, "Delete Row / Column"
    End If
    Exit Sub
ErrDelRC:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Delete Row/Col error: " & Err.Description, vbExclamation, "Error"
End Sub

' 17. SPLIT SELECTED ROW(S) IN DEMAND_VIEW TO A BRAND-NEW TRUCK (UNIQUE COLOUR)
Public Sub Split_Selected_Rows_To_New_Truck()
    Dim wb As Workbook, wsView As Worksheet, wsArch As Worksheet
    Dim oldId As String, newVeh As String, newId As String, newColor As String
    Dim totalCol As Long, lastRow As Long, r As Long, c As Long
    Dim selArea As Range, selRow As Range
    Dim movedRows As Object
    Dim nextArchR As Long, movedLines As Long, dtNow As Date, splitCan As Boolean, prevCalc As Long

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Or Not SheetExistsV16(wb, "Demand_Archive") Then Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    Set wsArch = wb.Worksheets("Demand_Archive")

    If ActiveSheet.Name <> "Demand_View" Or TypeName(Selection) <> "Range" Then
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

    newVeh = UCase(Trim(SafeInputBoxV18(movedRows.Count & " selected row(s) ko kis NAYI GAADI me shift karna hai?", "17. Split to New Truck", "", splitCan)))
    If splitCan Or newVeh = "" Then Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrSplit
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
    Call EndFastVbaV18(prevCalc)
    MsgBox movedRows.Count & " party row(s) (" & movedLines & " lines) nayi gaadi " & newVeh & " (" & newColor & " / " & newId & ") me shift ho gayi hain!", vbInformation, "Split Complete"
    Exit Sub
ErrSplit:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Split Truck error: " & Err.Description, vbExclamation, "Error"
End Sub

' 18. START NEW DAY (AUTO-BACKUP ARCHIVE FIRST, THEN CLEAR FOR FRESH DAY)
Public Sub Start_New_Day_With_Auto_Backup()
    Dim wb As Workbook, wsArch As Worksheet, wsView As Worksheet
    Dim ans As VbMsgBoxResult
    Set wb = ThisWorkbook
    If Not CheckSupervisorPinV18("Start New Day") Then Exit Sub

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
    Dim statusVal As String, obdVal As String, manCan As Boolean, prevCalc As Long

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
            defaultVeh = UCase(Trim(CStr(wsIn.Range("F13").Value)))
            If defaultVeh = "" Then defaultVeh = UCase(Trim(CStr(wsIn.Range("C13").Value)))
            If defaultVeh = "" Then defaultVeh = UCase(Trim(CStr(wsIn.Range("B1").Value)))
        End If
        targetVeh = UCase(Trim(SafeInputBoxV18("Gaadi / Vehicle Number likhein:", "19. Manual Demand - Gaadi No", defaultVeh, manCan)))
        If manCan Or targetVeh = "" Then Exit Sub
        dtNow = Now
        targetDemandId = BuildUniqueDemandIdV16(wb, targetVeh, dtNow)
        targetColor = GenerateUniqueColorCodeV16(wsArch, targetDemandId)
    End If

    chInput = Trim(SafeInputBoxV18("Plan Type / Channel likhein:" & vbCrLf & "1 = Standard | 2 = POS | 3 = Open Market", "Plan Channel", "3", manCan))
    If manCan Then Exit Sub
    If chInput = "2" Or UCase(chInput) = "POS" Then
        channelTag = "POS"
    ElseIf chInput = "3" Or InStr(1, UCase(chInput), "OPEN") > 0 Then
        channelTag = "OPEN_MARKET"
    Else
        channelTag = "STANDARD"
    End If

    drCode = UCase(Trim(SafeInputBoxV18("DR Code / POS Code likhein:", "DR / POS Code", "", manCan)))
    If manCan Or drCode = "" Then Exit Sub
    agNo = Trim(SafeInputBoxV18("Agency / AG No likhein (optional):", "Agency No", "", manCan))
    If manCan Then Exit Sub
    orderNo = UCase(Trim(SafeInputBoxV18("Order No / Sales Order (ya POS / Open Market Ref) likhein:", "Order No", IIf(channelTag = "POS", "POS-" & drCode, IIf(channelTag = "OPEN_MARKET", "OM-" & drCode, "")), manCan)))
    If manCan Then Exit Sub
    partyName = Trim(SafeInputBoxV18("Party Name likhein (blank chhodne par auto-name banega):", "Party Name", "", manCan))
    If manCan Then Exit Sub
    If partyName = "" Then partyName = IIf(agNo <> "", "AG-" & agNo & " (" & drCode & ")", drCode) & " [" & channelTag & "]"

    prodCode = Trim(SafeInputBoxV18("Product / Material Code likhein (Description apne aap Cleaned_Data se aayega):", "Product Code", "", manCan))
    If manCan Or prodCode = "" Then Exit Sub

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
    prodDesc = Trim(SafeInputBoxV18("Product Description confirm/edit karein:", "Product Description", prodDesc, manCan))
    If manCan Then Exit Sub
    If prodDesc = "" Then prodDesc = prodCode

    qtyStr = Trim(SafeInputBoxV18("Dispatch Quantity likhein:", "Quantity", "1", manCan))
    If manCan Then Exit Sub
    qtyVal = Val(qtyStr)
    If qtyVal <= 0 Then Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrMan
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
    Call EndFastVbaV18(prevCalc)
    MsgBox "Manual line (" & prodCode & " - " & prodDesc & ", Qty " & qtyVal & ") " & targetVeh & " (" & targetColor & ") me save & sync ho gayi hai!", vbInformation, "Manual Demand Saved"
    Exit Sub
ErrMan:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Manual Demand error: " & Err.Description, vbExclamation, "Error"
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
' V17 COLUMN AA / POS TOKEN CLEANERS + APP SHAPE BUTTON HELPER - MODULE 4
'====================================================================

Public Function HexToRgbV18(ByVal h As String) As Long
    HexToRgbV18 = RGB(CLng("&H" & Mid(h, 1, 2)), CLng("&H" & Mid(h, 3, 2)), CLng("&H" & Mid(h, 5, 2)))
End Function

Public Sub MakeBtnV18(ByVal ws As Worksheet, ByVal shpName As String, ByVal lbl As String, ByVal lPos As Double, ByVal tPos As Double, ByVal w As Double, ByVal h As Double, ByVal bgRgb As Long, ByVal bdRgb As Long, ByVal fgRgb As Long, ByVal onAct As String, Optional ByVal altAct As String = "", Optional ByVal rad As Double = 0.16, Optional ByVal algnLeft As Boolean = False, Optional ByVal fontSize As Double = 8.5)
    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes.AddShape(5, lPos, tPos, w, h)
    If shp Is Nothing Then Exit Sub
    shp.Name = shpName: shp.OnAction = onAct: shp.Placement = xlMoveAndSize: shp.Adjustments(1) = rad
    shp.DrawingObject.PrintObject = False
    If altAct <> "" Then shp.AlternativeText = altAct
    shp.Fill.Visible = True: shp.Fill.Solid: shp.Fill.ForeColor.RGB = bgRgb
    shp.Line.Visible = True: shp.Line.ForeColor.RGB = bdRgb: shp.Line.Weight = 1: shp.Shadow.Visible = False
    With shp.TextFrame2
        .WordWrap = False: .VerticalAnchor = 3: .MarginTop = 0: .MarginBottom = 0
        .MarginLeft = IIf(algnLeft, 7, 3): .MarginRight = 3: .TextRange.Text = lbl
        .TextRange.ParagraphFormat.Alignment = IIf(algnLeft, 1, 2)
        With .TextRange.Font
            .Name = "Calibri": .Size = fontSize: .Bold = True: .Fill.ForeColor.RGB = fgRgb
        End With
    End With
    On Error GoTo 0
End Sub

Public Sub AddDeckSpecBtnV18(ByVal ws As Worksheet, ByVal spec As String, _
    ByVal leftPos As Double, ByVal topPos As Double, ByVal btnWidth As Double, ByVal btnHeight As Double)
    Dim pts() As String
    pts = Split(spec, "|")
    If UBound(pts) < 4 Then Exit Sub
    MakeBtnV18 ws, "GD_BTN_" & pts(0), pts(1), leftPos, topPos, btnWidth, btnHeight, _
        HexToRgbV18(pts(2)), HexToRgbV18(pts(3)), HexToRgbV18(pts(4)), pts(0), "", 0.14, False
End Sub

Public Function GetOrCreateCleanSheetV16(ByVal wb As Workbook, ByVal shName As String) As Worksheet
    Dim ws As Worksheet
    Set ws = GetOrCreateSheetV16(wb, shName)
    ws.Cells.Clear
    Set GetOrCreateCleanSheetV16 = ws
End Function

Public Function FindColByHeaderV16(ByVal ws As Worksheet, ByVal hdrList As Variant, ByVal fallback As Long) As Long
    Dim i As Long, c As Long, lastC As Long, hTxt As String, cand As String
    lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For i = LBound(hdrList) To UBound(hdrList)
        cand = LCase(Trim(CStr(hdrList(i))))
        For c = 1 To lastC
            hTxt = LCase(Trim(CStr(ws.Cells(1, c).Value)))
            If hTxt = cand Then
                FindColByHeaderV16 = c
                Exit Function
            End If
        Next c
    Next i
    For i = LBound(hdrList) To UBound(hdrList)
        cand = LCase(Trim(CStr(hdrList(i))))
        For c = 1 To lastC
            hTxt = LCase(Trim(CStr(ws.Cells(1, c).Value)))
            If InStr(1, hTxt, cand) > 0 Then
                FindColByHeaderV16 = c
                Exit Function
            End If
        Next c
    Next i
    FindColByHeaderV16 = fallback
End Function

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

' (Build_Route_Wise_FG_Plans moved to Mod6 AppParity for faster execution & balanced <60KB modules)
`;

const V18_OFFLINE_SUITE_MOD4 = `
'====================================================================
' V18 OFFLINE PENDING SUMMARY & PROD PLAN (MACRO 21) - MODULE 4
'====================================================================

' 21. REBUILD PLANT-WISE, ROUTE-WISE PENDING SUMMARY & ORDER PRODUCTION PLAN
Public Sub Build_Pending_Summary_And_Prod_Plan()
    Dim wb As Workbook, wsClean As Worksheet, wsArch As Worksheet, wsFg As Worksheet
    Dim wsPlant As Worksheet, wsRt As Worksheet, wsProd As Worksheet
    Dim lastClean As Long, lastArch As Long, lastFg As Long, r As Long
    Dim colPlant As Long, colRoute As Long, colSku As Long, colDesc As Long, colOpen As Long, colSo As Long, colDr As Long
    Dim colFgSku As Long, colFgQty As Long
    Dim dictPlant As Object, dictRoute As Object, dictSku As Object, dictFg As Object, dictArchPlan As Object
    Dim plKey As String, rtKey As String, skuKey As String, descVal As String, openQ As Double, planQ As Double
    Dim arrTmp As Variant, keyItem As Variant, outR As Long

    Dim prevCalc As Long
    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Cleaned_Data") Then
        MsgBox "Cleaned_Data sheet abhi empty hai. Pehle Pending Order import karein.", vbExclamation, "Pending Summary"
        Exit Sub
    End If

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrPend
    Set wsClean = wb.Worksheets("Cleaned_Data")
    colSo = FindColByHeaderV16(wsClean, Array("Sales Order"), 1)
    colDr = FindColByHeaderV16(wsClean, Array("Sold-to Party", "DR Code"), 2)
    colRoute = FindColByHeaderV16(wsClean, Array("Route"), 4)
    colSku = FindColByHeaderV16(wsClean, Array("Product", "Material Code"), 6)
    colDesc = FindColByHeaderV16(wsClean, Array("Product Description"), 7)
    colOpen = FindColByHeaderV16(wsClean, Array("Open Quantity"), 8)
    colPlant = FindColByHeaderV16(wsClean, Array("Plant"), 17)

    lastClean = wsClean.Cells(wsClean.Rows.Count, colOpen).End(xlUp).Row
    lastArch = 1
    Set dictArchPlan = CreateObject("Scripting.Dictionary")
    If SheetExistsV16(wb, "Demand_Archive") Then
        Set wsArch = wb.Worksheets("Demand_Archive")
        lastArch = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastArch
            If InStr(1, UCase(Trim(CStr(wsArch.Cells(r, 12).Value))), "DEDUCTED") = 0 Then
                Dim ak As String
                ak = UCase(Trim(CStr(wsArch.Cells(r, 9).Value)))
                If ak <> "" Then dictArchPlan(ak) = Val(dictArchPlan(ak)) + Val(wsArch.Cells(r, 11).Value)
            End If
        Next r
    End If

    Set dictFg = CreateObject("Scripting.Dictionary")
    lastFg = 1
    If SheetExistsV16(wb, "FG_Stock_Master") Then
        Set wsFg = wb.Worksheets("FG_Stock_Master")
        colFgSku = FindColByHeaderV16(wsFg, Array("Material Code", "Product"), 1)
        colFgQty = FindColByHeaderV16(wsFg, Array("Current FG Stock", "Stock"), 3)
        lastFg = wsFg.Cells(wsFg.Rows.Count, colFgSku).End(xlUp).Row
        For r = 2 To lastFg
            skuKey = UCase(Trim(CStr(wsFg.Cells(r, colFgSku).Value)))
            If skuKey <> "" And InStr(1, UCase(CStr(wsFg.Cells(r, 2).Value)), "TOTAL") = 0 Then
                dictFg(skuKey) = Val(dictFg(skuKey)) + Val(wsFg.Cells(r, colFgQty).Value)
            End If
        Next r
    End If

    Set dictPlant = CreateObject("Scripting.Dictionary")
    Set dictRoute = CreateObject("Scripting.Dictionary")
    Set dictSku = CreateObject("Scripting.Dictionary")

    Dim cleanArr As Variant, maxC As Long
    maxC = Application.Max(colPlant, colRoute, colSku, colDesc, colOpen, 1)
    If lastClean >= 2 Then
        cleanArr = wsClean.Range(wsClean.Cells(1, 1), wsClean.Cells(lastClean, maxC)).Value
        For r = 2 To lastClean
            openQ = Val(cleanArr(r, colOpen))
            If openQ > 0 Then
                plKey = UCase(Trim(CStr(cleanArr(r, colPlant))))
                If plKey = "" Then plKey = "UNASSIGNED"
                rtKey = Trim(CStr(cleanArr(r, colRoute)))
                If rtKey = "" Then rtKey = "UNASSIGNED"
                skuKey = UCase(Trim(CStr(cleanArr(r, colSku))))
                descVal = Trim(CStr(cleanArr(r, colDesc)))

                dictPlant(plKey) = Val(dictPlant(plKey)) + openQ
                dictRoute(rtKey) = Val(dictRoute(rtKey)) + openQ
                If skuKey <> "" Then
                    If Not dictSku.Exists(skuKey) Then
                        dictSku.Add skuKey, Array(descVal, openQ)
                    Else
                        arrTmp = dictSku(skuKey)
                        arrTmp(1) = Val(arrTmp(1)) + openQ
                        dictSku(skuKey) = arrTmp
                    End If
                End If
            End If
        Next r
    End If

    ' 1) Pending_Plant_Summary
    Set wsPlant = GetOrCreateCleanSheetV16(wb, "Pending_Plant_Summary")
    wsPlant.Range("A1").Value = "PLANT-WISE PENDING SUMMARY (LIVE FORMULAS)"
    wsPlant.Range("A1:G1").Merge
    wsPlant.Range("A1").Interior.Color = RGB(33, 115, 70)
    wsPlant.Range("A1").Font.Bold = True
    wsPlant.Range("A1").Font.Color = RGB(255, 255, 255)
    wsPlant.Range("A2:G2").Value = Array("Plant Code", "SAP Open Bags", "Open MT (50kg)", "Planned Bags", "Unplanned Bags", "Est Trucks (18MT)", "Share %")
    With wsPlant.Range("A2:G2")
        .Interior.Color = RGB(20, 83, 49)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Borders.LineStyle = xlContinuous
    End With
    outR = 2
    Dim pColL As String, oColL As String, rtColL As String, skuColL As String
    pColL = Split(wsClean.Cells(1, colPlant).Address(True, False), "$")(0)
    oColL = Split(wsClean.Cells(1, colOpen).Address(True, False), "$")(0)
    rtColL = Split(wsClean.Cells(1, colRoute).Address(True, False), "$")(0)
    skuColL = Split(wsClean.Cells(1, colSku).Address(True, False), "$")(0)

    For Each keyItem In dictPlant.Keys
        outR = outR + 1
        wsPlant.Cells(outR, 1).Value = CStr(keyItem)
        If CStr(keyItem) = "UNASSIGNED" Then
            wsPlant.Cells(outR, 2).Value = Val(dictPlant(keyItem))
        Else
            wsPlant.Cells(outR, 2).Formula = "=IFERROR(SUMIF(Cleaned_Data!$" & pColL & "$2:$" & pColL & "$" & lastClean & ",A" & outR & ",Cleaned_Data!$" & oColL & "$2:$" & oColL & "$" & lastClean & "),0)"
        End If
        wsPlant.Cells(outR, 3).Formula = "=ROUND(B" & outR & "*50/1000,2)"
        wsPlant.Cells(outR, 4).Formula = "=IFERROR(SUMIF(Demand_Archive!$U$2:$U$" & Application.Max(2, lastArch) & ",A" & outR & ",Demand_Archive!$K$2:$K$" & Application.Max(2, lastArch) & "),0)"
        wsPlant.Cells(outR, 5).Formula = "=MAX(0,B" & outR & "-D" & outR & ")"
        wsPlant.Cells(outR, 6).Formula = "=ROUNDUP(E" & outR & "/360,0)"
        wsPlant.Cells(outR, 7).Formula = "=IFERROR(ROUND(B" & outR & "/SUM($B$3:$B$" & (2 + dictPlant.Count) & ")*100,1),0)"
        wsPlant.Range(wsPlant.Cells(outR, 1), wsPlant.Cells(outR, 7)).Borders.LineStyle = xlContinuous
        wsPlant.Cells(outR, 3).NumberFormat = "0.00"
    Next keyItem
    If outR >= 3 Then
        outR = outR + 1
        wsPlant.Cells(outR, 1).Value = "TOTAL"
        wsPlant.Cells(outR, 2).Formula = "=SUM(B3:B" & (outR - 1) & ")"
        wsPlant.Cells(outR, 3).Formula = "=SUM(C3:C" & (outR - 1) & ")"
        wsPlant.Cells(outR, 4).Formula = "=SUM(D3:D" & (outR - 1) & ")"
        wsPlant.Cells(outR, 5).Formula = "=SUM(E3:E" & (outR - 1) & ")"
        wsPlant.Cells(outR, 6).Formula = "=SUM(F3:F" & (outR - 1) & ")"
        wsPlant.Range(wsPlant.Cells(outR, 1), wsPlant.Cells(outR, 7)).Font.Bold = True
        wsPlant.Range(wsPlant.Cells(outR, 1), wsPlant.Cells(outR, 7)).Interior.Color = RGB(217, 234, 223)
        wsPlant.Range(wsPlant.Cells(outR, 1), wsPlant.Cells(outR, 7)).Borders.LineStyle = xlContinuous
    End If
    ApplySheetLayoutAndPrintV16 wsPlant, "Pending_Plant_Summary", 0, 18

    ' 2) Pending_Route_Summary
    Set wsRt = GetOrCreateCleanSheetV16(wb, "Pending_Route_Summary")
    wsRt.Range("A1").Value = "ROUTE-WISE PENDING SUMMARY (LIVE FORMULAS)"
    wsRt.Range("A1:F1").Merge
    wsRt.Range("A1").Interior.Color = RGB(33, 115, 70)
    wsRt.Range("A1").Font.Bold = True
    wsRt.Range("A1").Font.Color = RGB(255, 255, 255)
    wsRt.Range("A2:F2").Value = Array("Route", "SAP Open Bags", "Open MT", "Planned Bags", "Unplanned Bags", "Est Trucks")
    With wsRt.Range("A2:F2")
        .Interior.Color = RGB(20, 83, 49)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Borders.LineStyle = xlContinuous
    End With
    outR = 2
    For Each keyItem In dictRoute.Keys
        outR = outR + 1
        wsRt.Cells(outR, 1).Value = CStr(keyItem)
        wsRt.Cells(outR, 2).Formula = "=IFERROR(SUMIF(Cleaned_Data!$" & rtColL & "$2:$" & rtColL & "$" & lastClean & ",A" & outR & ",Cleaned_Data!$" & oColL & "$2:$" & oColL & "$" & lastClean & "),0)"
        wsRt.Cells(outR, 3).Formula = "=ROUND(B" & outR & "*50/1000,2)"
        wsRt.Cells(outR, 4).Formula = "=IFERROR(SUMIF(Demand_Archive!$D$2:$D$" & Application.Max(2, lastArch) & ",A" & outR & ",Demand_Archive!$K$2:$K$" & Application.Max(2, lastArch) & "),0)"
        wsRt.Cells(outR, 5).Formula = "=MAX(0,B" & outR & "-D" & outR & ")"
        wsRt.Cells(outR, 6).Formula = "=ROUNDUP(E" & outR & "/360,0)"
        wsRt.Range(wsRt.Cells(outR, 1), wsRt.Cells(outR, 6)).Borders.LineStyle = xlContinuous
        wsRt.Cells(outR, 3).NumberFormat = "0.00"
    Next keyItem
    ApplySheetLayoutAndPrintV16 wsRt, "Pending_Route_Summary", 0, 18

    ' 3) Order_Production_Plan (Variant vs FG Stock)
    Set wsProd = GetOrCreateCleanSheetV16(wb, "Order_Production_Plan")
    wsProd.Range("A1").Value = "ORDER PRODUCTION PLAN (VARIANT OPEN BAGS vs READY FG STOCK)"
    wsProd.Range("A1:I1").Merge
    wsProd.Range("A1").Interior.Color = RGB(33, 115, 70)
    wsProd.Range("A1").Font.Bold = True
    wsProd.Range("A1").Font.Color = RGB(255, 255, 255)
    wsProd.Range("A2:I2").Value = Array("Priority", "Material Code", "Product Description", "SAP Open Bags", "Planned Bags", "Ready FG Stock", "Net To Produce (Bags)", "Net Produce MT", "Status")
    With wsProd.Range("A2:I2")
        .Interior.Color = RGB(20, 83, 49)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Borders.LineStyle = xlContinuous
    End With
    outR = 2
    For Each keyItem In dictSku.Keys
        outR = outR + 1
        arrTmp = dictSku(keyItem)
        wsProd.Cells(outR, 1).Formula = "=IF(G" & outR & "<=0,""3. COVERED"",IF(F" & outR & "<=0,""1. CRITICAL (0 FG)"",""2. PRODUCE""))"
        wsProd.Cells(outR, 2).Value = CStr(keyItem)
        wsProd.Cells(outR, 3).Value = CStr(arrTmp(0))
        wsProd.Cells(outR, 4).Formula = "=IFERROR(SUMIF(Cleaned_Data!$" & skuColL & "$2:$" & skuColL & "$" & lastClean & ",B" & outR & ",Cleaned_Data!$" & oColL & "$2:$" & oColL & "$" & lastClean & "),0)"
        wsProd.Cells(outR, 5).Formula = "=IFERROR(SUMIF(Demand_Archive!$I$2:$I$" & Application.Max(2, lastArch) & ",B" & outR & ",Demand_Archive!$K$2:$K$" & Application.Max(2, lastArch) & "),0)"
        wsProd.Cells(outR, 6).Formula = "=IFERROR(SUMIF(FG_Stock_Master!$A$2:$A$" & Application.Max(2, lastFg) & ",B" & outR & ",FG_Stock_Master!$C$2:$C$" & Application.Max(2, lastFg) & "),0)"
        wsProd.Cells(outR, 7).Formula = "=MAX(0,D" & outR & "-F" & outR & ")"
        wsProd.Cells(outR, 8).Formula = "=ROUND(G" & outR & "*50/1000,2)"
        wsProd.Cells(outR, 9).Formula = "=IF(G" & outR & "<=0,""OK COVERED"",""SHORT - PRODUCE"")"
        wsProd.Range(wsProd.Cells(outR, 1), wsProd.Cells(outR, 9)).Borders.LineStyle = xlContinuous
        wsProd.Cells(outR, 8).NumberFormat = "0.00"
    Next keyItem
    If outR >= 3 Then
        outR = outR + 1
        wsProd.Cells(outR, 3).Value = "TOTAL PRODUCTION PLAN"
        wsProd.Cells(outR, 4).Formula = "=SUM(D3:D" & (outR - 1) & ")"
        wsProd.Cells(outR, 5).Formula = "=SUM(E3:E" & (outR - 1) & ")"
        wsProd.Cells(outR, 6).Formula = "=SUM(F3:F" & (outR - 1) & ")"
        wsProd.Cells(outR, 7).Formula = "=SUM(G3:G" & (outR - 1) & ")"
        wsProd.Cells(outR, 8).Formula = "=SUM(H3:H" & (outR - 1) & ")"
        wsProd.Range(wsProd.Cells(outR, 1), wsProd.Cells(outR, 9)).Font.Bold = True
        wsProd.Range(wsProd.Cells(outR, 1), wsProd.Cells(outR, 9)).Interior.Color = RGB(217, 234, 223)
        wsProd.Range(wsProd.Cells(outR, 1), wsProd.Cells(outR, 9)).Borders.LineStyle = xlContinuous
    End If
    ApplySheetLayoutAndPrintV16 wsProd, "Order_Production_Plan", 0, 18
    wsProd.Activate
    Call EndFastVbaV18(prevCalc)
    MsgBox "Plant Summary, Route Summary aur Order Production Plan live formulas ke saath rebuild ho gaye hain!", vbInformation, "Offline Pending Summary"
    Exit Sub
ErrPend:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Pending Summary error: " & Err.Description, vbExclamation, "Error"
End Sub
`;

const V18_APP_PARITY_MOD6 = `
'====================================================================
' GAADIDISPATCH V18 - MODULE 6: SPEED ENGINE, CANCEL SAFETY & APP PARITY
'====================================================================

Public gLastChromeStateV18 As String
Public gPageSetupCacheV18 As Object
Public gFittedSheetsV18 As Object
Public gFastVbaDepthV18 As Long
Public gInSyncShellV18 As Boolean

Public Sub ResetVbaUiCachesV18()
    gLastChromeStateV18 = ""
    gFastVbaDepthV18 = 0
    gInSyncShellV18 = False
    Set gPageSetupCacheV18 = CreateObject("Scripting.Dictionary")
    Set gFittedSheetsV18 = CreateObject("Scripting.Dictionary")
End Sub

Public Sub BeginFastVbaV18(Optional ByRef prevCalc As Long = -4105)
    On Error Resume Next
    If gFastVbaDepthV18 <= 0 Then
        prevCalc = Application.Calculation
        gFastVbaDepthV18 = 0
    End If
    gFastVbaDepthV18 = gFastVbaDepthV18 + 1
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    On Error GoTo 0
End Sub

Public Sub EndFastVbaV18(Optional ByVal prevCalc As Long = -4105)
    On Error Resume Next
    If gFastVbaDepthV18 > 0 Then gFastVbaDepthV18 = gFastVbaDepthV18 - 1
    If gFastVbaDepthV18 <= 0 Then
        gFastVbaDepthV18 = 0
        If prevCalc = xlCalculationManual Then
            Application.Calculation = xlCalculationManual
        Else
            Application.Calculation = xlCalculationAutomatic
        End If
        Application.EnableEvents = True
        Application.DisplayAlerts = True
        Application.ScreenUpdating = True
        If Not gInSyncShellV18 Then
            gInSyncShellV18 = True
            Call SyncActiveSheetAppShellV18(False)
            gInSyncShellV18 = False
        End If
    End If
    On Error GoTo 0
End Sub

Public Function SafeInputBoxV18(ByVal promptText As String, ByVal titleText As String, Optional ByVal defaultVal As String = "", Optional ByRef wasCancelled As Boolean = False) As String
    Dim rawStr As String
    rawStr = InputBox(promptText, titleText, defaultVal)
    wasCancelled = (StrPtr(rawStr) = 0)
    If wasCancelled Then
        SafeInputBoxV18 = ""
    Else
        SafeInputBoxV18 = rawStr
    End If
End Function

Public Sub FastSheetLayoutAndPrintV18(ByVal ws As Worksheet, ByVal sheetKey As String, ByVal vehCol As Long, ByVal minRowHeight As Double)
    Dim lastR As Long, lastC As Long, c As Long, r As Long, maxAutoR As Long
    Dim sk As String
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    lastC = ws.Cells.Find("*", , , , xlByColumns, xlPrevious).Column
    lastR = ws.Cells.Find("*", , , , xlByRows, xlPrevious).Row
    If lastC < 1 Then lastC = 1
    If lastR < 1 Then lastR = 1
    If lastC > 80 Then lastC = 80

    ws.Range(ws.Columns(1), ws.Columns(lastC)).EntireColumn.AutoFit
    For c = 1 To lastC
        If ws.Columns(c).ColumnWidth > 0 Then
            If ws.Columns(c).ColumnWidth < 11 Then
                ws.Columns(c).ColumnWidth = 11
            ElseIf ws.Columns(c).ColumnWidth < 56 Then
                ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 2.5
            Else
                ws.Columns(c).ColumnWidth = 56
            End If
        End If
    Next c

    If vehCol > 0 Then ApplyVehicleColWidthV16 ws, vehCol

    If lastR <= 120 Then
        ws.Rows("1:" & lastR).EntireRow.AutoFit
        For r = 1 To lastR
            If ws.Rows(r).RowHeight < minRowHeight Then ws.Rows(r).RowHeight = minRowHeight
        Next r
    Else
        maxAutoR = Application.Min(lastR, 25)
        ws.Rows("1:" & maxAutoR).EntireRow.AutoFit
        If lastR > 25 Then ws.Rows("26:" & lastR).RowHeight = minRowHeight + 2
    End If

    ApplyUniqueSheetTabColorV16 ws, sheetKey

    sk = UCase(ws.Name)
    If gPageSetupCacheV18 Is Nothing Then Set gPageSetupCacheV18 = CreateObject("Scripting.Dictionary")
    If Not gPageSetupCacheV18.Exists(sk) Or sk = "DEMAND_VIEW" Then
        ApplyPrintFitLandscapeNoColorV16 ws
        gPageSetupCacheV18(sk) = 1
    End If
    If Not gFittedSheetsV18 Is Nothing Then
        If gFittedSheetsV18.Exists(sk) Then gFittedSheetsV18.Remove sk
    End If
    On Error GoTo 0
End Sub

Public Sub Build_Route_Wise_FG_Plans()
    Dim wb As Workbook, wsClean As Worksheet, wsArch As Worksheet, wsFg As Worksheet, wsSum As Worksheet, wsRt As Worksheet
    Dim colRoute As Long, colDR As Long, colParty As Long, colSo As Long, colSku As Long, colDesc As Long, colOpen As Long, colPosAA As Long
    Dim colFgSku As Long, colFgQty As Long
    Dim lastClean As Long, lastCol As Long, lastFg As Long, r As Long, prevCalc As Long
    Dim cleanArr As Variant, fgPool As Object, dictPlanned As Object
    Dim dictRtAgg As Object, dictRtRows As Object
    Dim rtVal As String, drVal As String, partyVal As String, soVal As String, skuVal As String, descVal As String, skuNorm As String
    Dim rawOpen As Double, alreadyQ As Double, availQ As Double, fgRem As Double, allocQ As Double, shortQ As Double
    Dim planKey As String, rtKey As Variant, rtMeta As Variant, outR As Long, rtCol As Collection
    Dim rowItem As Variant, shName As String, totPending As Double, totAlloc As Double, totShort As Double

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Cleaned_Data") Then
        MsgBox "Cleaned_Data empty hai. Pehle Pending Order import karein.", vbExclamation, "Route FG Plan"
        Exit Sub
    End If

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrRt

    Set wsClean = wb.Worksheets("Cleaned_Data")
    Set wsArch = EnsureArchiveSheetV16(wb)
    lastCol = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column
    colSo = FindColV16(wsClean, "Sales Order", 4)
    colDR = FindColV16(wsClean, "Sold-to Party", 18)
    colParty = FindColV16(wsClean, "Sold to Party Name", 19)
    colRoute = FindColV16(wsClean, "Route", 20)
    colSku = FindColV16(wsClean, "Product", 32)
    colDesc = FindColV16(wsClean, "Product Description", 33)
    colOpen = FindColV16(wsClean, "Open Quantity", 62)
    colPosAA = FindPosOrAAColV17(wsClean)

    lastClean = wsClean.Cells(wsClean.Rows.Count, colOpen).End(xlUp).Row
    If lastClean < 2 Then
        Call EndFastVbaV18(prevCalc)
        MsgBox "Cleaned_Data me koi open orders nahi mile.", vbInformation, "Route FG Plan"
        Exit Sub
    End If

    Set fgPool = CreateObject("Scripting.Dictionary")
    If SheetExistsV16(wb, "FG_Stock_Master") Then
        Set wsFg = wb.Worksheets("FG_Stock_Master")
        colFgSku = FindColByHeaderV16(wsFg, Array("Material Code", "Product", "SKU"), 1)
        colFgQty = FindColByHeaderV16(wsFg, Array("Current FG Stock", "Stock", "Qty"), 3)
        lastFg = wsFg.Cells(wsFg.Rows.Count, colFgSku).End(xlUp).Row
        For r = 2 To lastFg
            skuNorm = NormalizeSkuKeyV17(CStr(wsFg.Cells(r, colFgSku).Value))
            If skuNorm <> "" And InStr(1, UCase(CStr(wsFg.Cells(r, 2).Value)), "TOTAL") = 0 Then
                fgPool(skuNorm) = Val(fgPool(skuNorm)) + Val(wsFg.Cells(r, colFgQty).Value)
            End If
        Next r
    End If

    ' Deduct open non-punched Demand_Archive qty from FG pool so live FG reflects unallocated stock
    Dim lastArch As Long, stUp As String
    lastArch = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastArch
        stUp = UCase(Trim(CStr(wsArch.Cells(r, 12).Value)))
        If InStr(1, stUp, "PUNCH") = 0 And InStr(1, stUp, "DEDUCT") = 0 Then
            skuNorm = NormalizeSkuKeyV17(CStr(wsArch.Cells(r, 9).Value))
            If skuNorm <> "" And fgPool.Exists(skuNorm) Then
                fgPool(skuNorm) = Application.Max(0, Val(fgPool(skuNorm)) - Val(wsArch.Cells(r, 11).Value))
            End If
        End If
    Next r

    Set dictPlanned = BuildPlannedQtyMapV16(wsArch)
    Set dictRtAgg = CreateObject("Scripting.Dictionary")
    Set dictRtRows = CreateObject("Scripting.Dictionary")

    Dim maxC As Long
    maxC = Application.Max(colSo, colDR, colParty, colRoute, colSku, colDesc, colOpen, colPosAA, 28)
    cleanArr = wsClean.Range(wsClean.Cells(1, 1), wsClean.Cells(lastClean, maxC)).Value

    For r = 2 To lastClean
        rawOpen = Val(cleanArr(r, colOpen))
        If rawOpen > 0 Then
            rtVal = Trim(CStr(cleanArr(r, colRoute)))
            If rtVal = "" Then rtVal = "UNASSIGNED"
            drVal = ""
            If maxC >= 27 Then drVal = UCase(CleanImportTokenV17(cleanArr(r, 27)))
            If drVal = "" And colPosAA > 0 And colPosAA <= maxC Then drVal = UCase(CleanImportTokenV17(cleanArr(r, colPosAA)))
            If drVal = "" Then drVal = UCase(CleanImportTokenV17(cleanArr(r, colDR)))
            soVal = UCase(CleanImportTokenV17(cleanArr(r, colSo)))
            partyVal = ""
            If maxC >= 28 Then partyVal = CleanImportTokenV17(cleanArr(r, 28))
            If partyVal = "" Then partyVal = CleanImportTokenV17(cleanArr(r, colParty))
            skuVal = CleanImportTokenV17(cleanArr(r, colSku))
            descVal = Trim(CStr(cleanArr(r, colDesc)))
            If descVal = "" Then descVal = skuVal

            planKey = drVal & "||" & soVal & "||" & UCase(skuVal)
            alreadyQ = IIf(dictPlanned.Exists(planKey), Val(dictPlanned(planKey)), 0#)
            If alreadyQ >= rawOpen Then
                dictPlanned(planKey) = alreadyQ - rawOpen
                availQ = 0
            Else
                availQ = rawOpen - alreadyQ
                dictPlanned(planKey) = 0
            End If

            If availQ > 0 Then
                skuNorm = NormalizeSkuKeyV17(skuVal)
                fgRem = IIf(fgPool.Exists(skuNorm), Val(fgPool(skuNorm)), 0#)
                allocQ = IIf(fgRem >= availQ, availQ, fgRem)
                fgPool(skuNorm) = fgRem - allocQ
                shortQ = availQ - allocQ

                If Not dictRtRows.Exists(rtVal) Then
                    Set rtCol = New Collection
                    dictRtRows.Add rtVal, rtCol
                    dictRtAgg.Add rtVal, Array(0#, 0#, 0#, 0#)
                End If
                dictRtRows(rtVal).Add Array(drVal, partyVal, soVal, skuVal, descVal, availQ, allocQ, shortQ)
                rtMeta = dictRtAgg(rtVal)
                rtMeta(0) = Val(rtMeta(0)) + 1
                rtMeta(1) = Val(rtMeta(1)) + availQ
                rtMeta(2) = Val(rtMeta(2)) + allocQ
                rtMeta(3) = Val(rtMeta(3)) + shortQ
                dictRtAgg(rtVal) = rtMeta
            End If
        End If
    Next r

    Set wsSum = GetOrCreateCleanSheetV16(wb, "Route_Summary")
    wsSum.Range("A1:I1").Value = Array("SR", "Route", "Order Lines", "Net Pending Qty", "FG Allocated Qty", "Shortage Qty", "Allocated Est. MT", "FG Coverage %", "Status")
    With wsSum.Range("A1:I1")
        .Interior.Color = RGB(2, 132, 199): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Borders.LineStyle = xlContinuous
    End With

    outR = 1
    totPending = 0: totAlloc = 0: totShort = 0
    For Each rtKey In dictRtAgg.Keys
        outR = outR + 1
        rtMeta = dictRtAgg(rtKey)
        totPending = totPending + Val(rtMeta(1))
        totAlloc = totAlloc + Val(rtMeta(2))
        totShort = totShort + Val(rtMeta(3))
        wsSum.Cells(outR, 1).Value = outR - 1
        wsSum.Cells(outR, 2).Value = CStr(rtKey)
        wsSum.Cells(outR, 3).Value = Val(rtMeta(0))
        wsSum.Cells(outR, 4).Value = Val(rtMeta(1))
        wsSum.Cells(outR, 5).Value = Val(rtMeta(2))
        wsSum.Cells(outR, 6).Formula = "=MAX(0,D" & outR & "-E" & outR & ")"
        wsSum.Cells(outR, 7).Formula = "=ROUND(E" & outR & "*50/1000,2)"
        wsSum.Cells(outR, 8).Formula = "=IF(D" & outR & ">0,ROUND(E" & outR & "/D" & outR & "*100,0),0)"
        wsSum.Cells(outR, 9).Formula = "=IF(F" & outR & "<=0,""READY"",""SHORT"")"
        wsSum.Cells(outR, 7).NumberFormat = "0.00"
        wsSum.Range(wsSum.Cells(outR, 1), wsSum.Cells(outR, 9)).Borders.LineStyle = xlContinuous
        If Val(rtMeta(3)) > 0 Then wsSum.Cells(outR, 6).Interior.Color = RGB(255, 228, 230)

        ' Build dedicated Route_<Route> sheet for top/active routes (safe 31-char sheet name)
        shName = Left("Route_" & Replace(Replace(Replace(Replace(Replace(CStr(rtKey), "/", "_"), "\", "_"), ":", "_"), "?", "_"), "*", "_"), 31)
        Set wsRt = GetOrCreateCleanSheetV16(wb, shName)
        wsRt.Range("A1").Value = "ROUTE FG PLAN - " & CStr(rtKey)
        wsRt.Range("A1:I1").Merge: wsRt.Range("A1").Interior.Color = RGB(2, 132, 199): wsRt.Range("A1").Font.Bold = True: wsRt.Range("A1").Font.Color = RGB(255, 255, 255)
        wsRt.Range("A2:I2").Value = Array("SR", "DR Code", "Party Name", "Sales Order", "Material Code", "Product Description", "Pending Qty", "FG Allocated", "Short Qty")
        With wsRt.Range("A2:I2")
            .Interior.Color = RGB(15, 23, 42): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Borders.LineStyle = xlContinuous
        End With
        Dim rr As Long: rr = 2
        For Each rowItem In dictRtRows(rtKey)
            rr = rr + 1
            wsRt.Cells(rr, 1).Value = rr - 2
            wsRt.Cells(rr, 2).Value = rowItem(0)
            wsRt.Cells(rr, 3).Value = rowItem(1)
            wsRt.Cells(rr, 4).Value = rowItem(2)
            wsRt.Cells(rr, 5).Value = rowItem(3)
            wsRt.Cells(rr, 6).Value = rowItem(4)
            wsRt.Cells(rr, 7).Value = Val(rowItem(5))
            wsRt.Cells(rr, 8).Value = Val(rowItem(6))
            wsRt.Cells(rr, 9).Formula = "=MAX(0,G" & rr & "-H" & rr & ")"
            wsRt.Range(wsRt.Cells(rr, 1), wsRt.Cells(rr, 9)).Borders.LineStyle = xlContinuous
            If Val(rowItem(7)) > 0 Then wsRt.Cells(rr, 9).Interior.Color = RGB(255, 228, 230)
        Next rowItem
        Call FastSheetLayoutAndPrintV18(wsRt, "route_planner", 0, 18)
    Next rtKey

    If outR >= 2 Then
        outR = outR + 1
        wsSum.Cells(outR, 2).Value = "GRAND TOTAL"
        wsSum.Cells(outR, 3).Formula = "=SUM(C2:C" & (outR - 1) & ")"
        wsSum.Cells(outR, 4).Formula = "=SUM(D2:D" & (outR - 1) & ")"
        wsSum.Cells(outR, 5).Formula = "=SUM(E2:E" & (outR - 1) & ")"
        wsSum.Cells(outR, 6).Formula = "=SUM(F2:F" & (outR - 1) & ")"
        wsSum.Cells(outR, 7).Formula = "=SUM(G2:G" & (outR - 1) & ")"
        wsSum.Range(wsSum.Cells(outR, 1), wsSum.Cells(outR, 9)).Font.Bold = True
        wsSum.Range(wsSum.Cells(outR, 1), wsSum.Cells(outR, 9)).Interior.Color = RGB(224, 242, 254)
        wsSum.Range(wsSum.Cells(outR, 1), wsSum.Cells(outR, 9)).Borders.LineStyle = xlContinuous
    End If

    Call FastSheetLayoutAndPrintV18(wsSum, "route_planner", 0, 18)
    wsSum.Activate
    Call EndFastVbaV18(prevCalc)
    MsgBox "Route_Summary aur " & dictRtAgg.Count & " Route_<Route> FG Plan sheets taiyar ho gayi hain!", vbInformation, "Route FG Plan Ready"
    Exit Sub
ErrRt:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Route FG Plan error: " & Err.Description, vbExclamation, "Error"
End Sub

' 22. BUILD FREIGHT SETTLEMENT LEDGER & MIS EXECUTIVE SUMMARY OFFLINE
Public Sub Build_Freight_And_MIS_Report()
    Dim wb As Workbook, wsArch As Worksheet, wsVeh As Worksheet, wsFr As Worksheet, wsMis As Worksheet
    Dim lastArch As Long, lastVeh As Long, r As Long, outR As Long, prevCalc As Long
    Dim dictTruck As Object, dictVehRate As Object, dId As String, vehNo As String
    Dim k As Variant, arrT As Variant, archArr As Variant

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_Archive") Then
        MsgBox "Demand_Archive khali hai. Pehle Demand save karein.", vbExclamation, "Freight & MIS"
        Exit Sub
    End If

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrFr
    Set wsArch = wb.Worksheets("Demand_Archive")
    lastArch = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row

    Set dictVehRate = CreateObject("Scripting.Dictionary")
    If SheetExistsV16(wb, "Vehicle_Master") Then
        Set wsVeh = wb.Worksheets("Vehicle_Master")
        lastVeh = wsVeh.Cells(wsVeh.Rows.Count, 2).End(xlUp).Row
        For r = 3 To lastVeh
            Dim vk As String
            vk = UCase(Trim(CStr(wsVeh.Cells(r, 2).Value)))
            If vk <> "" Then dictVehRate(vk) = Array(CStr(wsVeh.Cells(r, 3).Value), CStr(wsVeh.Cells(r, 8).Value), Val(wsVeh.Cells(r, 9).Value))
        Next r
    End If

    Set dictTruck = CreateObject("Scripting.Dictionary")
    If lastArch >= 2 Then
        archArr = wsArch.Range("A1:N" & lastArch).Value
        For r = 2 To lastArch
            dId = Trim(CStr(archArr(r, 1)))
            If dId <> "" Then
                If Not dictTruck.Exists(dId) Then
                    dictTruck.Add dId, Array(CStr(archArr(r, 2)), CStr(archArr(r, 3)), CStr(archArr(r, 4)), CStr(archArr(r, 14)), CStr(archArr(r, 13)), Val(archArr(r, 11)), CStr(archArr(r, 12)))
                Else
                    arrT = dictTruck(dId)
                    arrT(5) = Val(arrT(5)) + Val(archArr(r, 11))
                    dictTruck(dId) = arrT
                End If
            End If
        Next r
    End If

    Set wsFr = GetOrCreateCleanSheetV16(wb, "Freight_Settlement_Ledger")
    wsFr.Range("A1").Value = "TRANSPORTER FREIGHT SETTLEMENT LEDGER (LIVE FORMULAS)"
    wsFr.Range("A1:N1").Merge
    wsFr.Range("A1").Interior.Color = RGB(33, 115, 70): wsFr.Range("A1").Font.Bold = True: wsFr.Range("A1").Font.Color = RGB(255, 255, 255)
    wsFr.Range("A2:N2").Value = Array("SR", "DateTime", "Demand ID", "Colour", "Vehicle No", "Route", "Transporter", "SAP OBD", "Bags", "Planned MT", "Base Freight (Rs)", "Detention (Rs)", "Net Payable (Rs)", "Status")
    With wsFr.Range("A2:N2")
        .Interior.Color = RGB(20, 83, 49): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Borders.LineStyle = xlContinuous
    End With

    outR = 2
    For Each k In dictTruck.Keys
        outR = outR + 1
        arrT = dictTruck(k)
        vehNo = UCase(Trim(CStr(arrT(1))))
        Dim tptName As String, rMode As String, rRate As Double, baseFr As Double, mtVal As Double
        mtVal = Round(Val(arrT(5)) * 50 / 1000, 2)
        tptName = "-": baseFr = 0
        If dictVehRate.Exists(vehNo) Then
            Dim vm As Variant
            vm = dictVehRate(vehNo)
            tptName = CStr(vm(0)): rMode = UCase(CStr(vm(1))): rRate = Val(vm(2))
            If rMode = "FIXED_TRIP" Then
                baseFr = rRate
            ElseIf rMode = "PER_BAG" Then
                baseFr = Round(rRate * Val(arrT(5)), 0)
            Else
                baseFr = Round(rRate * mtVal, 0)
            End If
        End If
        wsFr.Cells(outR, 1).Value = outR - 2: wsFr.Cells(outR, 2).Value = arrT(0): wsFr.Cells(outR, 3).Value = CStr(k)
        wsFr.Cells(outR, 4).Value = arrT(3): wsFr.Cells(outR, 5).Value = vehNo: wsFr.Cells(outR, 6).Value = arrT(2)
        wsFr.Cells(outR, 7).Value = tptName: wsFr.Cells(outR, 8).Value = arrT(4): wsFr.Cells(outR, 9).Value = Val(arrT(5))
        wsFr.Cells(outR, 10).Formula = "=ROUND(I" & outR & "*50/1000,2)"
        wsFr.Cells(outR, 11).Value = baseFr: wsFr.Cells(outR, 12).Value = 0
        wsFr.Cells(outR, 13).Formula = "=K" & outR & "+L" & outR: wsFr.Cells(outR, 14).Value = arrT(6)
        wsFr.Cells(outR, 10).NumberFormat = "0.00"
        wsFr.Range(wsFr.Cells(outR, 1), wsFr.Cells(outR, 14)).Borders.LineStyle = xlContinuous
    Next k
    If outR >= 3 Then
        outR = outR + 1
        wsFr.Cells(outR, 8).Value = "GRAND TOTAL"
        wsFr.Cells(outR, 9).Formula = "=SUM(I3:I" & (outR - 1) & ")"
        wsFr.Cells(outR, 10).Formula = "=SUM(J3:J" & (outR - 1) & ")"
        wsFr.Cells(outR, 11).Formula = "=SUM(K3:K" & (outR - 1) & ")"
        wsFr.Cells(outR, 12).Formula = "=SUM(L3:L" & (outR - 1) & ")"
        wsFr.Cells(outR, 13).Formula = "=SUM(M3:M" & (outR - 1) & ")"
        wsFr.Range(wsFr.Cells(outR, 1), wsFr.Cells(outR, 14)).Font.Bold = True
        wsFr.Range(wsFr.Cells(outR, 1), wsFr.Cells(outR, 14)).Interior.Color = RGB(217, 234, 223)
        wsFr.Range(wsFr.Cells(outR, 1), wsFr.Cells(outR, 14)).Borders.LineStyle = xlContinuous
    End If
    Call FastSheetLayoutAndPrintV18(wsFr, "Freight_Settlement_Ledger", 0, 18)

    Set wsMis = GetOrCreateCleanSheetV16(wb, "MIS_Executive_Summary")
    wsMis.Range("A1").Value = "OFFLINE MIS EXECUTIVE SUMMARY"
    wsMis.Range("A1:C1").Merge
    wsMis.Range("A1").Interior.Color = RGB(33, 115, 70): wsMis.Range("A1").Font.Bold = True: wsMis.Range("A1").Font.Color = RGB(255, 255, 255)
    wsMis.Range("A3").Value = "Total Vehicle Trips:": wsMis.Range("B3").Formula = "=IFERROR(COUNTA(Freight_Settlement_Ledger!C3:C" & Application.Max(3, outR - 1) & "),0)"
    wsMis.Range("A4").Value = "Total Planned Bags:": wsMis.Range("B4").Formula = "=IFERROR(SUM(Demand_Archive!K:K),0)"
    wsMis.Range("A5").Value = "Total Planned MT:": wsMis.Range("B5").Formula = "=IFERROR(ROUND(B4*50/1000,2),0)"
    wsMis.Range("A6").Value = "Total Net Freight Payable (Rs):": wsMis.Range("B6").Formula = "=IFERROR(SUM(Freight_Settlement_Ledger!M3:M" & Application.Max(3, outR - 1) & "),0)"
    wsMis.Range("A3:B6").Borders.LineStyle = xlContinuous
    Call FastSheetLayoutAndPrintV18(wsMis, "MIS_Executive_Summary", 0, 18)
    wsFr.Activate
    Call EndFastVbaV18(prevCalc)
    MsgBox "Freight Settlement Ledger aur MIS Summary Vehicle_Master rates ke saath update ho gaye!", vbInformation, "Freight & MIS Ready"
    Exit Sub
ErrFr:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Freight & MIS error: " & Err.Description, vbExclamation, "Error"
End Sub

' 23. IMPORT SAP VL06O / BILLING FILE & RUN 0-ERROR RECONCILIATION OFFLINE
Public Sub Run_SAP_VL06O_Reconciliation()
    Dim fPath As Variant, wbSrc As Workbook, wsSrc As Worksheet, wb As Workbook, wsArch As Worksheet, wsReco As Worksheet
    Dim lastSrc As Long, lastArch As Long, r As Long, prevCalc As Long
    Dim cSo As Long, cDr As Long, cSku As Long, cQty As Long, cObd As Long, cVeh As Long, cPlant As Long
    Dim dictSap As Object, dictPlan As Object, k As String, outR As Long, gapCount As Long, varItem As Variant
    Dim srcArr As Variant, archArr As Variant, maxSrcC As Long

    fPath = Application.GetOpenFilename("Excel & CSV Files (*.xlsx;*.xls;*.xlsm;*.csv),*.xlsx;*.xls;*.xlsm;*.csv", , "Select SAP VL06O / Billing Sheet for Reconciliation")
    If VarType(fPath) = vbBoolean Then Exit Sub

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_Archive") Then
        MsgBox "Demand_Archive empty hai.", vbExclamation, "VL06O Reco"
        Exit Sub
    End If

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrReco
    Set wbSrc = Workbooks.Open(CStr(fPath), ReadOnly:=True)
    Set wsSrc = wbSrc.Worksheets(1)
    cSo = FindColByHeaderV16(wsSrc, Array("Sales Order", "Reference Document", "SO"), 1)
    cDr = FindColByHeaderV16(wsSrc, Array("Sold-to Party", "Ship-To Party", "DR Code", "Customer"), 2)
    cSku = FindColByHeaderV16(wsSrc, Array("Material", "Product", "SKU"), 3)
    cQty = FindColByHeaderV16(wsSrc, Array("Delivery quantity", "Billed Quantity", "Actual Quantity", "Qty"), 4)
    cObd = FindColByHeaderV16(wsSrc, Array("Delivery", "OBD", "Billing Document"), 5)
    cVeh = FindColByHeaderV16(wsSrc, Array("Vehicle", "Truck", "Means of Trans. ID", "Trailer"), 6)
    cPlant = FindColByHeaderV16(wsSrc, Array("Plant", "Shipping Point"), 7)

    lastSrc = wsSrc.Cells(wsSrc.Rows.Count, cSku).End(xlUp).Row
    maxSrcC = Application.Max(cSo, cDr, cSku, cQty, cObd, cVeh, cPlant, 1)
    Set dictSap = CreateObject("Scripting.Dictionary")
    If lastSrc >= 2 Then
        srcArr = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastSrc, maxSrcC)).Value
        For r = 2 To lastSrc
            Dim sSo As String, sDr As String, sSku As String, sQty As Double, sVeh As String, sPl As String, sObd As String
            sSo = UCase(Trim(CStr(srcArr(r, cSo)))): sDr = UCase(Trim(CStr(srcArr(r, cDr))))
            sSku = UCase(Trim(CStr(srcArr(r, cSku)))): sQty = Val(srcArr(r, cQty))
            sObd = Trim(CStr(srcArr(r, cObd))): sVeh = UCase(Trim(CStr(srcArr(r, cVeh))))
            sPl = UCase(Trim(CStr(srcArr(r, cPlant))))
            If sSku <> "" And sQty <> 0 Then
                k = sSo & "||" & sDr & "||" & sSku
                If Not dictSap.Exists(k) Then
                    dictSap.Add k, Array(sQty, sVeh, sPl, sObd)
                Else
                    Dim curArr As Variant: curArr = dictSap(k)
                    curArr(0) = Val(curArr(0)) + sQty
                    If curArr(1) = "" Then curArr(1) = sVeh
                    If curArr(2) = "" Then curArr(2) = sPl
                    dictSap(k) = curArr
                End If
            End If
        Next r
    End If
    wbSrc.Close False
    Set wbSrc = Nothing

    Set wsArch = wb.Worksheets("Demand_Archive")
    lastArch = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
    Set wsReco = GetOrCreateCleanSheetV16(wb, "360_Full_Reconciliation")
    wsReco.Range("A1").Value = "OFFLINE SAP VL06O 360 RECONCILIATION & SUGGESTION SHEET"
    wsReco.Range("A1:K1").Merge
    wsReco.Range("A1").Interior.Color = RGB(33, 115, 70): wsReco.Range("A1").Font.Bold = True: wsReco.Range("A1").Font.Color = RGB(255, 255, 255)
    wsReco.Range("A2:K2").Value = Array("Status / Suggestion", "Demand ID", "Plan Gaadi", "SAP Gaadi", "Sales Order", "DR Code", "SKU", "Planned Qty", "SAP Billed Qty", "Diff Qty", "SAP OBD / Plant")
    With wsReco.Range("A2:K2")
        .Interior.Color = RGB(20, 83, 49): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Borders.LineStyle = xlContinuous
    End With

    Set dictPlan = CreateObject("Scripting.Dictionary")
    outR = 2: gapCount = 0
    If lastArch >= 2 Then
        archArr = wsArch.Range("A1:U" & lastArch).Value
        For r = 2 To lastArch
            Dim pSo As String, pDr As String, pSku As String, pQty As Double, pVeh As String, pDid As String, pPl As String
            pDid = CStr(archArr(r, 1)): pVeh = UCase(Trim(CStr(archArr(r, 3)))): pDr = UCase(Trim(CStr(archArr(r, 6))))
            pSo = UCase(Trim(CStr(archArr(r, 7)))): pSku = UCase(Trim(CStr(archArr(r, 9)))): pQty = Val(archArr(r, 11))
            pPl = UCase(Trim(CStr(archArr(r, 21))))
            k = pSo & "||" & pDr & "||" & pSku
            dictPlan(k) = 1

            Dim sapQty As Double, sapVeh As String, sapPl As String, sapObd As String, stTxt As String
            If dictSap.Exists(k) Then
                varItem = dictSap(k): sapQty = Val(varItem(0)): sapVeh = CStr(varItem(1)): sapPl = CStr(varItem(2)): sapObd = CStr(varItem(3))
            Else
                sapQty = 0: sapVeh = "-": sapPl = pPl: sapObd = "-"
            End If

            If sapQty = pQty And (sapVeh = "" Or sapVeh = "-" Or sapVeh = pVeh) Then
                stTxt = "OK MATCHED"
            ElseIf sapQty = 0 Then
                stTxt = "OBD PENDING IN SAP": gapCount = gapCount + 1
            ElseIf sapVeh <> "" And sapVeh <> "-" And sapVeh <> pVeh Then
                stTxt = "GAADI SWITCH (" & pVeh & " -> " & sapVeh & ")": gapCount = gapCount + 1
            Else
                stTxt = "QTY MISMATCH (Sync Qty)": gapCount = gapCount + 1
            End If

            outR = outR + 1
            wsReco.Cells(outR, 1).Value = stTxt: wsReco.Cells(outR, 2).Value = pDid: wsReco.Cells(outR, 3).Value = pVeh
            wsReco.Cells(outR, 4).Value = sapVeh: wsReco.Cells(outR, 5).Value = pSo: wsReco.Cells(outR, 6).Value = pDr
            wsReco.Cells(outR, 7).Value = pSku: wsReco.Cells(outR, 8).Value = pQty: wsReco.Cells(outR, 9).Value = sapQty
            wsReco.Cells(outR, 10).Formula = "=I" & outR & "-H" & outR: wsReco.Cells(outR, 11).Value = sapObd & " (Pl:" & sapPl & ")"
            wsReco.Range(wsReco.Cells(outR, 1), wsReco.Cells(outR, 11)).Borders.LineStyle = xlContinuous
            If stTxt <> "OK MATCHED" Then wsReco.Range(wsReco.Cells(outR, 1), wsReco.Cells(outR, 11)).Interior.Color = RGB(255, 241, 242)
        Next r
    End If

    For Each varItem In dictSap.Keys
        If Not dictPlan.Exists(CStr(varItem)) Then
            outR = outR + 1: gapCount = gapCount + 1
            Dim spPts() As String, svArr As Variant
            spPts = Split(CStr(varItem), "||"): svArr = dictSap(CStr(varItem))
            wsReco.Cells(outR, 1).Value = "UNPLANNED SAP BILL (Create/Link Demand)": wsReco.Cells(outR, 2).Value = "UNPLANNED"
            wsReco.Cells(outR, 4).Value = CStr(svArr(1)): wsReco.Cells(outR, 5).Value = spPts(0)
            wsReco.Cells(outR, 6).Value = spPts(1): wsReco.Cells(outR, 7).Value = spPts(2)
            wsReco.Cells(outR, 8).Value = 0: wsReco.Cells(outR, 9).Value = Val(svArr(0))
            wsReco.Cells(outR, 10).Formula = "=I" & outR & "-H" & outR: wsReco.Cells(outR, 11).Value = CStr(svArr(3)) & " (Pl:" & CStr(svArr(2)) & ")"
            wsReco.Range(wsReco.Cells(outR, 1), wsReco.Cells(outR, 11)).Borders.LineStyle = xlContinuous
            wsReco.Range(wsReco.Cells(outR, 1), wsReco.Cells(outR, 11)).Interior.Color = RGB(255, 247, 237)
        End If
    Next varItem

    Call FastSheetLayoutAndPrintV18(wsReco, "360_Full_Reconciliation", 0, 18)
    wsReco.Activate
    Call EndFastVbaV18(prevCalc)
    MsgBox "SAP VL06O Reconciliation complete! Total GAPS / Action Items found: " & gapCount, vbInformation, "360 Reconciliation"
    Exit Sub
ErrReco:
    On Error Resume Next
    If Not wbSrc Is Nothing Then wbSrc.Close False
    Call EndFastVbaV18(prevCalc)
    MsgBox "VL06O Reco error: " & Err.Description, vbExclamation, "Error"
End Sub

' 25. SYNC DR_AGENCY_ROUTE_MASTER LOOKUP INTO CLEANED_DATA
Public Sub Sync_Master_Lookup_To_Cleaned()
    Dim wb As Workbook, wsMaster As Worksheet, wsClean As Worksheet
    Dim lastM As Long, lastC As Long, r As Long, updatedCnt As Long, prevCalc As Long
    Dim dictM As Object, drK As String, colDr As Long, colRt As Long, colSm As Long, colMgr As Long
    Dim mArr As Variant

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "DR_Agency_Route_Master") Or Not SheetExistsV16(wb, "Cleaned_Data") Then
        MsgBox "DR_Agency_Route_Master ya Cleaned_Data missing hai.", vbExclamation, "Master Sync"
        Exit Sub
    End If

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrSyncM
    Set wsMaster = wb.Worksheets("DR_Agency_Route_Master"): Set wsClean = wb.Worksheets("Cleaned_Data")
    lastM = wsMaster.Cells(wsMaster.Rows.Count, 2).End(xlUp).Row
    Set dictM = CreateObject("Scripting.Dictionary")
    For r = 3 To lastM
        drK = UCase(Trim(CStr(wsMaster.Cells(r, 2).Value)))
        If drK <> "" Then dictM(drK) = Array(Trim(CStr(wsMaster.Cells(r, 5).Value)), Trim(CStr(wsMaster.Cells(r, 9).Value)), Trim(CStr(wsMaster.Cells(r, 10).Value)))
    Next r

    colDr = FindColByHeaderV16(wsClean, Array("Sold-to Party", "DR Code"), 2)
    colRt = FindColByHeaderV16(wsClean, Array("Route"), 4)
    colSm = FindColByHeaderV16(wsClean, Array("Salesman"), 0)
    colMgr = FindColByHeaderV16(wsClean, Array("Sales Manager"), 0)
    If colSm = 0 Then
        colSm = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column + 1
        wsClean.Cells(1, colSm).Value = "Salesman": wsClean.Cells(1, colSm).Interior.Color = RGB(31, 78, 120): wsClean.Cells(1, colSm).Font.Bold = True: wsClean.Cells(1, colSm).Font.Color = RGB(255, 255, 255)
    End If
    If colMgr = 0 Then
        colMgr = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column + 1
        wsClean.Cells(1, colMgr).Value = "Sales Manager": wsClean.Cells(1, colMgr).Interior.Color = RGB(31, 78, 120): wsClean.Cells(1, colMgr).Font.Bold = True: wsClean.Cells(1, colMgr).Font.Color = RGB(255, 255, 255)
    End If

    lastC = wsClean.Cells(wsClean.Rows.Count, colDr).End(xlUp).Row
    updatedCnt = 0
    For r = 2 To lastC
        drK = UCase(Trim(CStr(wsClean.Cells(r, colDr).Value)))
        If dictM.Exists(drK) Then
            mArr = dictM(drK)
            If Trim(CStr(wsClean.Cells(r, colRt).Value)) = "" And CStr(mArr(0)) <> "" Then wsClean.Cells(r, colRt).Value = CStr(mArr(0))
            If CStr(mArr(1)) <> "" Then wsClean.Cells(r, colSm).Value = CStr(mArr(1))
            If CStr(mArr(2)) <> "" Then wsClean.Cells(r, colMgr).Value = CStr(mArr(2))
            updatedCnt = updatedCnt + 1
        End If
    Next r
    Call FastSheetLayoutAndPrintV18(wsClean, "Cleaned_Data", 0, 18)
    Call EndFastVbaV18(prevCalc)
    MsgBox updatedCnt & " Pending Order rows DR_Agency_Route_Master ke saath sync ho gayi hain!", vbInformation, "Master Lookup Sync"
    Exit Sub
ErrSyncM:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Master Sync error: " & Err.Description, vbExclamation, "Error"
End Sub

' 26. AGENCY-WISE SHORT VARIANT BREAKDOWN RENDERER (SEQUENTIAL #1 -> #N FG ALLOCATION)
Public Sub Render_Agency_Short_Breakdown_V18(ByVal wsIn As Worksheet, ByVal grpOrder As Collection, ByVal dictGrp As Object, ByVal skuOrder As Collection, ByVal dictSku As Object, ByVal dictMatCell As Object, ByVal startRow As Long)
    Dim wb As Workbook, wsFg As Worksheet, wsArch As Worksheet
    Dim fgPool As Object, colFgSku As Long, colFgQty As Long, lastFg As Long, lastArch As Long, r As Long
    Dim skuKey As Variant, grpKey As Variant, skuNorm As String, stUp As String
    Dim gInfo As Variant, gIdx As Long, demQ As Double, fgAvail As Double, allocQ As Double, shortQ As Double
    Dim outR As Long, hdrR As Long, totR As Long, totDem As Double, totAlloc As Double, totShort As Double
    Dim shortCnt As Long, fillClr As Long, hdrClr As Long, txtClr As Long

    Set wb = ThisWorkbook
    Set fgPool = CreateObject("Scripting.Dictionary")
    If SheetExistsV16(wb, "FG_Stock_Master") Then
        Set wsFg = wb.Worksheets("FG_Stock_Master")
        colFgSku = FindColByHeaderV16(wsFg, Array("Material Code", "Product", "SKU"), 1)
        colFgQty = FindColByHeaderV16(wsFg, Array("Current FG Stock", "Stock", "Qty"), 3)
        lastFg = wsFg.Cells(wsFg.Rows.Count, colFgSku).End(xlUp).Row
        For r = 2 To lastFg
            skuNorm = NormalizeSkuKeyV17(CStr(wsFg.Cells(r, colFgSku).Value))
            If skuNorm <> "" And InStr(1, UCase(CStr(wsFg.Cells(r, 2).Value)), "TOTAL") = 0 Then
                fgPool(skuNorm) = Val(fgPool(skuNorm)) + Val(wsFg.Cells(r, colFgQty).Value)
            End If
        Next r
    End If

    If SheetExistsV16(wb, "Demand_Archive") Then
        Set wsArch = wb.Worksheets("Demand_Archive")
        lastArch = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastArch
            stUp = UCase(Trim(CStr(wsArch.Cells(r, 12).Value)))
            If InStr(1, stUp, "PUNCH") = 0 And InStr(1, stUp, "DEDUCT") = 0 Then
                skuNorm = NormalizeSkuKeyV17(CStr(wsArch.Cells(r, 9).Value))
                If skuNorm <> "" And fgPool.Exists(skuNorm) Then
                    fgPool(skuNorm) = Application.Max(0, Val(fgPool(skuNorm)) - Val(wsArch.Cells(r, 11).Value))
                End If
            End If
        Next r
    End If

    wsIn.Rows(startRow).RowHeight = 24
    wsIn.Range(wsIn.Cells(startRow, 12), wsIn.Cells(startRow, 18)).Merge
    wsIn.Cells(startRow, 12).Value = "Agency-Wise Short Variant Check (Sequential #1 -> #N FG Allocation)"
    With wsIn.Cells(startRow, 12)
        .Interior.Color = RGB(159, 18, 57): .Font.Name = "Calibri": .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .IndentLevel = 1: .VerticalAlignment = xlCenter
    End With

    hdrR = startRow + 1
    wsIn.Rows(hdrR).RowHeight = 22
    wsIn.Range(wsIn.Cells(hdrR, 12), wsIn.Cells(hdrR, 18)).Value = Array("Agency / DR", "Party Name", "SKU / Variant", "Demand Bags", "Alloc FG", "Short Bags", "Status")
    With wsIn.Range(wsIn.Cells(hdrR, 12), wsIn.Cells(hdrR, 18))
        .Interior.Color = RGB(241, 245, 249): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(30, 41, 59)
        .VerticalAlignment = xlCenter: .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
    End With

    outR = hdrR
    totDem = 0: totAlloc = 0: totShort = 0: shortCnt = 0
    For Each grpKey In grpOrder
        gInfo = dictGrp(CStr(grpKey))
        gIdx = CLng(gInfo(0))
        GetDrGroupPaletteV18 gIdx, fillClr, hdrClr, txtClr
        For Each skuKey In skuOrder
            Dim ck As String: ck = CStr(skuKey) & "||" & CStr(grpKey)
            demQ = IIf(dictMatCell.Exists(ck), CDbl(dictMatCell(ck)), 0#)
            If demQ > 0 Then
                skuNorm = NormalizeSkuKeyV17(CStr(skuKey))
                fgAvail = IIf(fgPool.Exists(skuNorm), Val(fgPool(skuNorm)), 0#)
                allocQ = IIf(fgAvail >= demQ, demQ, fgAvail)
                fgPool(skuNorm) = fgAvail - allocQ
                shortQ = demQ - allocQ

                totDem = totDem + demQ: totAlloc = totAlloc + allocQ: totShort = totShort + shortQ
                If shortQ > 0 Then shortCnt = shortCnt + 1

                outR = outR + 1
                wsIn.Rows(outR).RowHeight = 21
                wsIn.Cells(outR, 12).Value = "#" & gIdx & " " & CStr(gInfo(1))
                wsIn.Cells(outR, 13).Value = CStr(gInfo(2))
                wsIn.Cells(outR, 14).Value = CStr(dictSku(CStr(skuKey)))
                wsIn.Cells(outR, 15).Value = demQ
                wsIn.Cells(outR, 16).Value = allocQ
                wsIn.Cells(outR, 17).Formula = "=MAX(0,O" & outR & "-P" & outR & ")"
                wsIn.Cells(outR, 18).Formula = "=IF(Q" & outR & "<=0,""FG READY"",""SHORT ""&Q" & outR & ")"

                With wsIn.Range(wsIn.Cells(outR, 12), wsIn.Cells(outR, 18))
                    .Font.Name = "Calibri": .Font.Size = 9.5: .VerticalAlignment = xlCenter
                    .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
                    .Interior.Color = IIf(shortQ > 0, RGB(255, 241, 242), fillClr)
                End With
                wsIn.Cells(outR, 12).Interior.Color = hdrClr: wsIn.Cells(outR, 12).Font.Bold = True: wsIn.Cells(outR, 12).Font.Color = txtClr
                wsIn.Range(wsIn.Cells(outR, 15), wsIn.Cells(outR, 17)).NumberFormat = "#,##0"
                wsIn.Range(wsIn.Cells(outR, 15), wsIn.Cells(outR, 17)).HorizontalAlignment = xlRight
                If shortQ > 0 Then
                    wsIn.Cells(outR, 17).Font.Bold = True: wsIn.Cells(outR, 17).Font.Color = RGB(159, 18, 57)
                    wsIn.Cells(outR, 18).Font.Bold = True: wsIn.Cells(outR, 18).Font.Color = RGB(159, 18, 57)
                Else
                    wsIn.Cells(outR, 18).Font.Color = RGB(6, 95, 70)
                End If
            End If
        Next skuKey
    Next grpKey

    totR = outR + 1
    wsIn.Rows(totR).RowHeight = 23
    wsIn.Cells(totR, 14).Value = "SHORT CHECK TOTAL"
    wsIn.Cells(totR, 15).Formula = "=SUM(O" & (hdrR + 1) & ":O" & outR & ")"
    wsIn.Cells(totR, 16).Formula = "=SUM(P" & (hdrR + 1) & ":P" & outR & ")"
    wsIn.Cells(totR, 17).Formula = "=SUM(Q" & (hdrR + 1) & ":Q" & outR & ")"
    wsIn.Cells(totR, 18).Value = IIf(shortCnt = 0, "ALL FG READY", shortCnt & " SHORT LINES")
    With wsIn.Range(wsIn.Cells(totR, 12), wsIn.Cells(totR, 18))
        .Interior.Color = IIf(shortCnt > 0, RGB(255, 228, 230), RGB(236, 253, 245))
        .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True
        .Font.Color = IIf(shortCnt > 0, RGB(159, 18, 57), RGB(6, 95, 70))
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin
    End With
    wsIn.Range(wsIn.Cells(totR, 15), wsIn.Cells(totR, 17)).NumberFormat = "#,##0"
    wsIn.Range(wsIn.Cells(totR, 15), wsIn.Cells(totR, 17)).HorizontalAlignment = xlRight
End Sub

' 27. EXPRESS 1-LINE ENTRY (Ctrl+E): "GAADI DR1 DR2..." OR "H DR1 DR2" -> AUTO HOLD-N
Public Sub Express_One_Line_Entry_V18()
    Dim wb As Workbook, wsIn As Worksheet, wsArch As Worksheet
    Dim rawExpr As String, expCan As Boolean, pIdx As Long
    Dim tokVeh As String, tokParties As String, spPos As Long
    Dim nextHold As Long, lastA As Long, r As Long, vStr As String, nHold As Long

    Set wb = ThisWorkbook
    Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input")
    rawExpr = Trim(CStr(wsIn.Range("F25").Value))
    If rawExpr = "" Then
        rawExpr = Trim(SafeInputBoxV18("1-Line Express Entry (Gaadi + DR/Agency sequence ek line me likhein):" & vbCrLf & _
            "Examples:" & vbCrLf & "  RJ14GA1234 81 82 POS1717" & vbCrLf & "  H 205 206   (Gate Hold -> auto HOLD-1, HOLD-2...)", "1-Line Express [Ctrl+E]", "", expCan))
        If expCan Or rawExpr = "" Then Exit Sub
    End If

    rawExpr = Replace(Replace(rawExpr, ":", " "), "|", " ")
    Do While InStr(rawExpr, "  ") > 0: rawExpr = Replace(rawExpr, "  ", " "): Loop
    spPos = InStr(rawExpr, " ")
    If spPos <= 1 Then
        MsgBox "Kam se kam Gaadi No aur 1 DR/Agency likhein (e.g. RJ14GA1234 81 82).", vbExclamation, "1-Line Express"
        Exit Sub
    End If

    tokVeh = UCase(Trim(Left(rawExpr, spPos - 1)))
    tokParties = Trim(Mid(rawExpr, spPos + 1))

    If tokVeh = "H" Or tokVeh = "HOLD" Then
        nextHold = 1
        If SheetExistsV16(wb, "Demand_Archive") Then
            Set wsArch = wb.Worksheets("Demand_Archive")
            lastA = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
            For r = 2 To lastA
                vStr = UCase(Trim(CStr(wsArch.Cells(r, 3).Value)))
                If Left(vStr, 5) = "HOLD-" Then
                    nHold = CLng(Val(Mid(vStr, 6)))
                    If nHold >= nextHold Then nextHold = nHold + 1
                End If
            Next r
        End If
        tokVeh = "HOLD-" & nextHold
    End If

    wsIn.Range("F13").Value = tokVeh
    wsIn.Range("F14").Value = tokParties
    wsIn.Range("F25").Value = rawExpr
    Call Refresh_PreDemand_Matrix_Preview

    If MsgBox("1-Line Express parsed!" & vbCrLf & "Gaadi: " & tokVeh & vbCrLf & "Parties: " & tokParties & vbCrLf & vbCrLf & "Abhi Demand Generate karein?", vbYesNo + vbQuestion, "1-Line Express Ready") = vbYes Then
        Call Run_Demand_In_Typed_Sequence
    End If
End Sub

' 28. AGENCY-WISE SHORT VARIANT CHECK BUTTON
Public Sub Check_Agency_Wise_Short_Variants_V18()
    Dim wb As Workbook, wsIn As Worksheet, pStr As String, canFlag As Boolean
    Set wb = ThisWorkbook
    Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input")
    pStr = Trim(CStr(wsIn.Range("F14").Value))
    If pStr = "" Then
        pStr = Trim(SafeInputBoxV18("Agency / DR Sequence enter karein (jinka Sequential #1 -> #N FG Stock Check karna hai):", "Agency Short Check", "", canFlag))
        If canFlag Or pStr = "" Then Exit Sub
        wsIn.Range("F14").Value = pStr
    End If
    Call Refresh_PreDemand_Matrix_Preview
    On Error Resume Next
    Dim cFound As Range
    Set cFound = wsIn.Range("L8:L500").Find("Agency-Wise Short Variant Check", LookIn:=xlValues, LookAt:=xlPart)
    If Not cFound Is Nothing Then cFound.Select
    On Error GoTo 0
End Sub

' 29. SMART PARTY FINDER & APPEND TO F14
Public Sub Smart_Party_Finder_And_Append_V18()
    Dim wb As Workbook, wsIn As Worksheet, wsClean As Worksheet, wsArch As Worksheet
    Dim q As String, canF As Boolean, colSO As Long, colDR As Long, colParty As Long, colRoute As Long, colAg As Long, colCode As Long, colOpen As Long, colAA As Long
    Dim lastClean As Long, maxC As Long, r As Long, cleanArr As Variant, dictPlanned As Object, dictHits As Object
    Dim drV As String, ptV As String, rtV As String, agV As String, soV As String, skuV As String, qOpen As Double, alQ As Double, avQ As Double
    Dim menuTxt As String, hitOrder As Collection, idx As Long, pickStr As String, pickCan As Boolean, curF14 As String, addTok As String

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Cleaned_Data") Then
        MsgBox "Cleaned_Data abhi khaali hai.", vbExclamation, "Party Finder"
        Exit Sub
    End If
    q = UCase(Trim(SafeInputBoxV18("Party Name, DR Code, Agency No, Route, ya SKU likhein:", "Smart Party Finder", "", canF)))
    If canF Or q = "" Then Exit Sub

    Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input")
    Set wsClean = wb.Worksheets("Cleaned_Data")
    Set wsArch = EnsureArchiveSheetV16(wb)
    colSO = FindColV16(wsClean, "Sales Order", 4): colDR = FindColV16(wsClean, "Sold-to Party", 18)
    colParty = FindColV16(wsClean, "Sold to Party Name", 19): colRoute = FindColV16(wsClean, "Route", 20)
    colAg = FindColV16(wsClean, "Agency", 21): colCode = FindColV16(wsClean, "Product", 32)
    colOpen = FindColV16(wsClean, "Open Quantity", 62): colAA = FindPosOrAAColV17(wsClean)

    lastClean = wsClean.Cells(wsClean.Rows.Count, colOpen).End(xlUp).Row
    If lastClean < 2 Then Exit Sub
    maxC = Application.Max(colSO, colDR, colParty, colRoute, colAg, colCode, colOpen, colAA, 28)
    cleanArr = wsClean.Range(wsClean.Cells(1, 1), wsClean.Cells(lastClean, maxC)).Value
    Set dictPlanned = BuildPlannedQtyMapV16(wsArch)
    Set dictHits = CreateObject("Scripting.Dictionary")
    Set hitOrder = New Collection

    For r = 2 To lastClean
        qOpen = Val(cleanArr(r, colOpen))
        If qOpen > 0 Then
            drV = ""
            If maxC >= 27 Then drV = UCase(CleanImportTokenV17(cleanArr(r, 27)))
            If drV = "" And colAA > 0 And colAA <= maxC Then drV = UCase(CleanImportTokenV17(cleanArr(r, colAA)))
            If drV = "" Then drV = UCase(CleanImportTokenV17(cleanArr(r, colDR)))
            ptV = IIf(maxC >= 28 And CleanImportTokenV17(cleanArr(r, 28)) <> "", CleanImportTokenV17(cleanArr(r, 28)), CleanImportTokenV17(cleanArr(r, colParty)))
            rtV = Trim(CStr(cleanArr(r, colRoute)))
            agV = UCase(CleanImportTokenV17(cleanArr(r, colAg)))
            soV = UCase(CleanImportTokenV17(cleanArr(r, colSO)))
            skuV = CleanImportTokenV17(cleanArr(r, colCode))
            If InStr(1, UCase(drV & " " & ptV & " " & rtV & " " & agV & " " & skuV), q) > 0 Then
                Dim pk As String: pk = drV & "||" & soV & "||" & UCase(skuV)
                alQ = IIf(dictPlanned.Exists(pk), Val(dictPlanned(pk)), 0#)
                avQ = Application.Max(0, qOpen - alQ)
                If avQ > 0 Then
                    If Not dictHits.Exists(drV) Then
                        dictHits.Add drV, Array(drV, ptV, rtV, avQ)
                        hitOrder.Add drV
                    Else
                        Dim tmpA As Variant: tmpA = dictHits(drV): tmpA(3) = Val(tmpA(3)) + avQ: dictHits(drV) = tmpA
                    End If
                End If
            End If
        End If
    Next r

    If hitOrder.Count = 0 Then
        MsgBox "'" & q & "' ke liye koi unplanned pending party nahi mili.", vbInformation, "Party Finder"
        Exit Sub
    End If

    menuTxt = "Matching Unplanned Parties (" & hitOrder.Count & "):" & vbCrLf & vbCrLf
    For idx = 1 To Application.Min(15, hitOrder.Count)
        Dim ha As Variant: ha = dictHits(CStr(hitOrder(idx)))
        menuTxt = menuTxt & idx & ". " & ha(0) & " | " & Left(CStr(ha(1)), 28) & " | R-" & ha(2) & " | " & ha(3) & "b" & vbCrLf
    Next idx
    pickStr = UCase(Trim(SafeInputBoxV18(menuTxt & vbCrLf & "Add karne ke liye Number (1-" & Application.Min(15, hitOrder.Count) & ") ya ALL likhein:", "Append Party to F14", "1", pickCan)))
    If pickCan Or pickStr = "" Then Exit Sub

    curF14 = Trim(CStr(wsIn.Range("F14").Value))
    If pickStr = "ALL" Then
        For idx = 1 To Application.Min(15, hitOrder.Count)
            addTok = CStr(hitOrder(idx))
            If InStr(1, " " & UCase(curF14) & " ", " " & addTok & " ") = 0 Then curF14 = Trim(curF14 & " " & addTok)
        Next idx
    ElseIf IsNumeric(pickStr) And CLng(Val(pickStr)) >= 1 And CLng(Val(pickStr)) <= hitOrder.Count Then
        addTok = CStr(hitOrder(CLng(Val(pickStr))))
        If InStr(1, " " & UCase(curF14) & " ", " " & addTok & " ") = 0 Then curF14 = Trim(curF14 & " " & addTok)
    End If
    wsIn.Range("F14").Value = curF14
    Call Refresh_PreDemand_Matrix_Preview
End Sub

' 30. PICK VEHICLE FROM VEHICLE_MASTER OR AUTO GATE HOLD-N
Public Sub Pick_Vehicle_Or_Gate_Hold_V18()
    Dim wb As Workbook, wsIn As Worksheet, wsVeh As Worksheet, wsArch As Worksheet
    Dim menuTxt As String, lastV As Long, r As Long, cnt As Long, pick As String, canF As Boolean
    Dim vehList As Collection, nextHold As Long, lastA As Long, vStr As String, nHold As Long

    Set wb = ThisWorkbook
    Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input")
    Set vehList = New Collection
    menuTxt = "0. GATE HOLD (Auto HOLD-1, HOLD-2...)" & vbCrLf
    If SheetExistsV16(wb, "Vehicle_Master") Then
        Set wsVeh = wb.Worksheets("Vehicle_Master")
        lastV = wsVeh.Cells(wsVeh.Rows.Count, 2).End(xlUp).Row
        cnt = 0
        For r = 3 To Application.Min(lastV, 20)
            vStr = UCase(Trim(CStr(wsVeh.Cells(r, 2).Value)))
            If vStr <> "" Then
                cnt = cnt + 1
                vehList.Add vStr
                menuTxt = menuTxt & cnt & ". " & vStr & " (" & Trim(CStr(wsVeh.Cells(r, 3).Value)) & " | " & Val(wsVeh.Cells(r, 7).Value) & "b)" & vbCrLf
            End If
        Next r
    End If
    pick = UCase(Trim(SafeInputBoxV18(menuTxt & vbCrLf & "Number chunein (0 = HOLD) ya sidha Gaadi No likhein:", "Truck / Gate HOLD Picker", "0", canF)))
    If canF Or pick = "" Then Exit Sub

    If pick = "0" Or pick = "HOLD" Or pick = "H" Then
        nextHold = 1
        If SheetExistsV16(wb, "Demand_Archive") Then
            Set wsArch = wb.Worksheets("Demand_Archive")
            lastA = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
            For r = 2 To lastA
                vStr = UCase(Trim(CStr(wsArch.Cells(r, 3).Value)))
                If Left(vStr, 5) = "HOLD-" Then
                    nHold = CLng(Val(Mid(vStr, 6)))
                    If nHold >= nextHold Then nextHold = nHold + 1
                End If
            Next r
        End If
        wsIn.Range("F13").Value = "HOLD-" & nextHold
    ElseIf IsNumeric(pick) And CLng(Val(pick)) >= 1 And CLng(Val(pick)) <= vehList.Count Then
        wsIn.Range("F13").Value = CStr(vehList(CLng(Val(pick))))
    Else
        wsIn.Range("F13").Value = pick
    End If
End Sub

' 31. CLONE ACTIVE DEMAND TO ANOTHER TRUCK (Ctrl+M)
Public Sub Clone_Active_Demand_To_New_Truck_V18()
    Dim wb As Workbook, wsView As Worksheet, wsArch As Worksheet
    Dim srcId As String, newVeh As String, newId As String, newClr As String, canF As Boolean
    Dim lastA As Long, r As Long, nextR As Long, prevCalc As Long, clonedCnt As Long, dtNow As Date

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_Archive") Then Exit Sub
    Set wsArch = wb.Worksheets("Demand_Archive")
    If SheetExistsV16(wb, "Demand_View") Then
        Set wsView = wb.Worksheets("Demand_View")
        srcId = Trim(CStr(wsView.Cells(2, 7).Value))
        If Right(UCase(srcId), 8) = "_DEMANDS" Then srcId = ""
    End If
    If srcId = "" Then
        srcId = Trim(SafeInputBoxV18("Kaun si Demand ID clone karni hai?", "Clone Demand", "", canF))
        If canF Or srcId = "" Then Exit Sub
    End If

    newVeh = UCase(Trim(SafeInputBoxV18("Demand '" & srcId & "' ko kis NAYI GAADI par clone karna hai?", "Clone to New Truck", "", canF)))
    If canF Or newVeh = "" Then Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrCln
    dtNow = Now
    newId = BuildUniqueDemandIdV16(wb, newVeh, dtNow)
    newClr = GenerateUniqueColorCodeV16(wsArch, newId)
    lastA = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
    nextR = lastA + 1: clonedCnt = 0
    For r = 2 To lastA
        If UCase(Trim(CStr(wsArch.Cells(r, 1).Value))) = UCase(srcId) Then
            wsArch.Rows(r).Copy Destination:=wsArch.Rows(nextR)
            wsArch.Cells(nextR, 1).Value = newId
            wsArch.Cells(nextR, 2).Value = dtNow
            wsArch.Cells(nextR, 3).Value = newVeh
            wsArch.Cells(nextR, 12).Value = "Planned"
            wsArch.Cells(nextR, 13).Value = ""
            wsArch.Cells(nextR, 14).Value = newClr
            nextR = nextR + 1: clonedCnt = clonedCnt + 1
        End If
    Next r
    If clonedCnt > 0 Then
        Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
        Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)
        Call ReloadSingleDemandIntoViewV17(wb, wsArch, newId)
    End If
    Call EndFastVbaV18(prevCalc)
    MsgBox IIf(clonedCnt > 0, clonedCnt & " lines nayi gaadi " & newVeh & " (" & newClr & ") me clone ho gayi hain!", "Source Demand ID nahi mili."), vbInformation, "Clone Demand"
    Exit Sub
ErrCln:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Clone error: " & Err.Description, vbExclamation, "Error"
End Sub

' 32. TOGGLE AFTER-CREATE MODE (OPEN DEMAND_VIEW vs STAY ON QUICK_INPUT)
Public Sub Toggle_After_Create_View_V18()
    Dim wsIn As Worksheet, cur As String
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    cur = UCase(Trim(CStr(wsIn.Range("A31").Value)))
    If cur = "STAY_DRAFT" Then
        wsIn.Range("A31").Value = "OPEN_DEMAND"
        wsIn.Range("J25").Value = "After: Demand"
    Else
        wsIn.Range("A31").Value = "STAY_DRAFT"
        wsIn.Range("J25").Value = "After: Stay"
    End If
    wsIn.Range("A31").Font.Color = RGB(15, 23, 42)
End Sub

' 33. FAST CLEAR QUICK_INPUT FORM + PREVIEW
Public Sub Clear_Quick_Input_Fast_V18()
    Dim wsIn As Worksheet
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    wsIn.Range("F13:F17").Value = ""
    wsIn.Range("F16").Value = "STANDARD"
    wsIn.Range("F25").Value = ""
    wsIn.Range("L8:Z600").Clear
    wsIn.Range("O6").Formula = "=0"
    wsIn.Range("R6").Value = "Cleared"
    On Error Resume Next
    wsIn.Range("F13").Select
    On Error GoTo 0
End Sub

Public Sub Show_Shortcut_CheatSheet_V18()
    MsgBox "GAADIDISPATCH V18 KEYBOARD SHORTCUTS:" & vbCrLf & vbCrLf & _
           "  Ctrl + Enter    ->  1. Generate Demand (Typed Sequence)" & vbCrLf & _
           "  Ctrl + E        ->  1-Line Express Entry (incl. H -> HOLD-N)" & vbCrLf & _
           "  Ctrl + M        ->  Clone Active Demand to New Truck" & vbCrLf & _
           "  Ctrl + Q        ->  Jump Back to Quick_Input Home" & vbCrLf & _
           "  F8              ->  Cycle Standard App / SAP Fiori / Excel View" & vbCrLf & _
           "  F9              ->  SAP T-Code Quick Command Box" & vbCrLf & _
           "  Ctrl + Shift + E -> Toggle Standard / Excel Ribbon" & vbCrLf & _
           "  Ctrl + Shift + F -> Quick Grid Auto-Fit & Row Height Flex", _
           vbInformation, "Shortcuts & Quick Keys"
End Sub
`;

const V18_OFFLINE_MASTER_MOD3 = `
Public Sub StyleToPaletteV18(ByVal sty As String, ByRef bgH As String, ByRef bdH As String, ByRef fgH As String)
    Select Case sty
        Case "G": bgH = "217346": bdH = "145331": fgH = "FFFFFF"
        Case "M": bgH = "ECFDF5": bdH = "10B981": fgH = "065F46"
        Case "B": bgH = "EFF6FF": bdH = "3B82F6": fgH = "1E40AF"
        Case "BL": bgH = "2563EB": bdH = "1D4ED8": fgH = "FFFFFF"
        Case "A": bgH = "FEF3C7": bdH = "F59E0B": fgH = "92400E"
        Case "I": bgH = "EEF2FF": bdH = "6366F1": fgH = "3730A3"
        Case "T": bgH = "F0FDFA": bdH = "14B8A6": fgH = "0F766E"
        Case "R": bgH = "FFE4E6": bdH = "F43F5E": fgH = "9F1239"
        Case "S": bgH = "F8FAFC": bdH = "94A3B8": fgH = "1E293B"
        Case "D": bgH = "1E293B": bdH = "334155": fgH = "E2E8F0"
        Case "DP": bgH = "3B0764": bdH = "6B21A8": fgH = "E9D5FF"
        Case "DE": bgH = "064E3B": bdH = "10B981": fgH = "6EE7B7"
        Case "DR": bgH = "450A0A": bdH = "991B1B": fgH = "FCA5A5"
        Case "F1": bgH = "0070F2": bdH = "0057C2": fgH = "FFFFFF"
        Case "F2": bgH = "EBF3FF": bdH = "B6D4FE": fgH = "0057C2"
        Case "FD": bgH = "283B4F": bdH = "3B526B": fgH = "E2ECF7"
        Case "FN": bgH = "1D2D3E": bdH = "1D2D3E": fgH = "FFFFFF"
        Case "FB": bgH = "0070F2": bdH = "62A8FF": fgH = "FFFFFF"
        Case Else: bgH = "FFFFFF": bdH = "CBD5E1": fgH = "1F2937"
    End Select
End Sub

Public Sub Render_Excel_RibbonV18(ByVal wsIn As Worksheet, Optional ByVal activeTab As String = "home")
    Dim i As Long, tabK As String, tabArr() As String, cmdArr() As String
    Dim xPos As Double, yTop As Double, bW As Double, maxR As Double
    Dim pts() As String, isAct As Boolean, isF As Boolean, bgH As String, bdH As String, fgH As String

    tabK = LCase(Trim(activeTab))
    If tabK = "" Then tabK = "home"
    On Error Resume Next
    For i = wsIn.Shapes.Count To 1 Step -1
        If Left(UCase(wsIn.Shapes(i).Name), 7) = "GD_RIB_" Then wsIn.Shapes(i).Delete
    Next i
    On Error GoTo 0

    wsIn.Rows(1).RowHeight = 24: wsIn.Rows(2).RowHeight = 27
    With wsIn.Range("D1:R1")
        .ClearContents: .Interior.Color = RGB(243, 242, 241)
        .Borders.LineStyle = xlNone: .Borders(xlEdgeTop).LineStyle = xlContinuous: .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Color = RGB(212, 212, 212): .Borders(xlEdgeBottom).Color = RGB(212, 212, 212)
    End With
    With wsIn.Range("D2:R2")
        .ClearContents: .Interior.Color = RGB(255, 255, 255): .Borders.LineStyle = xlNone
        .Borders(xlEdgeBottom).LineStyle = xlContinuous: .Borders(xlEdgeBottom).Color = RGB(209, 213, 219)
    End With

    ReDim tabArr(0 To 6)
    tabArr(0) = "file|File|44": tabArr(1) = "home|Home|52": tabArr(2) = "data|Data & Masters|86"
    tabArr(3) = "sap|SAP / VL06O|78": tabArr(4) = "reports|Reports & MIS|84": tabArr(5) = "tools|Tools & Admin|80": tabArr(6) = "view|View|46"

    xPos = wsIn.Range("D1").Left + 4: yTop = wsIn.Rows(1).Top + 2.5
    For i = 0 To 6
        pts = Split(tabArr(i), "|"): bW = Val(pts(2)): isF = (pts(0) = "file"): isAct = (pts(0) = tabK)
        If isF Then
            bgH = IIf(isAct, "217346", "185C37"): bdH = "145331": fgH = "FFFFFF"
        ElseIf isAct Then
            bgH = "FFFFFF": bdH = "217346": fgH = "217346"
        Else
            bgH = "F3F2F1": bdH = "D4D4D4": fgH = "323130"
        End If
        MakeBtnV18 wsIn, "GD_RIB_TAB_" & UCase(pts(0)), pts(1), xPos, yTop, bW, 19, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", "TAB:" & pts(0), 0.14, False
        xPos = xPos + bW + 3
    Next i

    maxR = wsIn.Range("R1").Left + wsIn.Range("R1").Width - 4
    MakeBtnV18 wsIn, "GD_RIB_TOP_IMP", "Import", maxR - 56, yTop, 54, 19, HexToRgbV18("217346"), HexToRgbV18("145331"), HexToRgbV18("FFFFFF"), "OnRibbonButtonClickV18", "MACRO:Import_Pending_Order_File", 0.16, False
    MakeBtnV18 wsIn, "GD_RIB_TOP_TCD", "T-Code [F9]", maxR - 130, yTop, 70, 19, HexToRgbV18("EEF2FF"), HexToRgbV18("6366F1"), HexToRgbV18("3730A3"), "OnRibbonButtonClickV18", "MACRO:Open_SAP_TCode_Search_V18", 0.16, False
    MakeBtnV18 wsIn, "GD_RIB_TOP_SAP", "SAP Fiori", maxR - 202, yTop, 68, 19, HexToRgbV18("0070F2"), HexToRgbV18("0057C2"), HexToRgbV18("FFFFFF"), "OnRibbonButtonClickV18", "VIEW:sap", 0.16, False
    MakeBtnV18 wsIn, "GD_RIB_TOP_STD", "App View", maxR - 274, yTop, 68, 19, HexToRgbV18("ECFDF5"), HexToRgbV18("10B981"), HexToRgbV18("065F46"), "OnRibbonButtonClickV18", "VIEW:standard", 0.16, False

    Select Case tabK
        Case "file": cmdArr = Split("Open Pending|MACRO:Import_Pending_Order_File|M;Save Demand|MACRO:Save_Current_Demand_Record|M;A4 Demand Print|MACRO:Print_Demand_A4_Menu_V18|A;Rule 55 Challan|MACRO:Print_Delivery_Challan_V18|B;A5 Gate Challan|MACRO:Print_A5_Gate_Challan_V18|BL;Party Slips|MACRO:Print_Party_Delivery_Slips_V18|T;Bay Sequence|MACRO:Build_Loading_Sequence_Manifest_V18|I;Export PDF|MACRO:Export_Active_Sheet_PDF_V18|G;EOD Wizard|MACRO:Run_EOD_Closing_Wizard_V18|M;Start New Day|MACRO:Start_New_Day_With_Auto_Backup|R", ";")
        Case "data": cmdArr = Split("Pending Orders|SHEET:Cleaned_Data|W;Demand Archive|SHEET:Demand_Archive|W;Rem Balance|SHEET:Remaining_Open_Balance|S;Master Sheet|SHEET:Master_Sheet,Vehicle_Master|W;Row-Wise|SHEET:Demand_Row_Wise|T;All Merged|SHEET:All_Demands_Merged|W;All Indiv|SHEET:All_Demands_Individual|W;Loading Floor|SHEET:Loading_Floor_Guard|M;Bay Sequence|SHEET:Loading_Sequence|I", ";")
        Case "sap": cmdArr = Split("T-Code [F9]|MACRO:Open_SAP_TCode_Search_V18|F1;VL06O Reco|MACRO:Run_SAP_VL06O_Reconciliation|B;VL06O Sheet|SHEET:Truck_Date_Reco,360_Full_Reconciliation|M;OBD Punch|SHEET:OBD_Punch_Sheet|B;Mark SAP OBD|MACRO:Mark_SAP_OBD_Punched|B;Export Punch|MACRO:Export_SAP_Punch_List|B;Daily Audit|MACRO:Run_Daily_Audit_Health_Check_V18|R;SAP Horizon [F8]|VIEW:sap|F1", ";")
        Case "reports": cmdArr = Split("Ops Radar|SHEET:Ops_Radar_Reports|I;MIS Executive|SHEET:MIS_Executive_Summary|M;Freight Ledger|SHEET:Freight_Settlement_Ledger|W;Route Plan|SHEET:Route_Summary,Pending_Route_Summary|W;FG Ops|SHEET:FG_Stock_Master|W;Dispatch Reg|SHEET:Dispatch_Reg_Summary,Dispatch_Reg_Details|W;Prod Plan|SHEET:Order_Production_Plan|A;Audit Health|MACRO:Run_Daily_Audit_Health_Check_V18|R;Freight/MIS Run|MACRO:Build_Freight_And_MIS_Report|M", ";")
        Case "tools": cmdArr = Split("Popup [F4]|MACRO:Open_Quick_Popup_Window_V18|I;Search [Ctrl+K]|MACRO:Quick_Search_Anywhere_V18|S;WhatsApp [Alt+W]|MACRO:Paste_WhatsApp_To_QuickInput_V18|M;Bulk 50 Trucks|MACRO:Bulk_Multi_Truck_Batch_V18|I;Skipped Orders|MACRO:Find_Skipped_Open_Orders_V18|A;Add Party|MACRO:Add_Party_To_Current_Demand|M;Change Gaadi|MACRO:Change_Vehicle_No_Current_Demand|A;Split Truck|MACRO:Split_Selected_Rows_To_New_Truck|I;Manual / POS|MACRO:Add_Manual_Demand_Line|I;PIN Guard|MACRO:Manage_Supervisor_Pin_V18|R", ";")
        Case "view": cmdArr = Split("Standard App|VIEW:standard|I;SAP Fiori [F8]|VIEW:sap|F1;Fit Screen|ACTION:FITSCREEN|T;Row Ht -|FLEX:ROW_MINUS|W;Row Ht +|FLEX:ROW_PLUS|W;Col Wd -|FLEX:COL_MINUS|W;Col Wd +|FLEX:COL_PLUS|W;Size / Zoom|MACRO:Select_Excel_Theme_Zoom_V18|S;Grid Flex|MACRO:Quick_Grid_AutoFit_And_Flex|T;Self-Builder|SHEET:Self_Builder_Studio|I;Rebuild UI|MACRO:Setup_Demand_System|G", ";")
        Case Else: cmdArr = Split("Quick Input|SHEET:Quick_Input|M;Popup [F4]|MACRO:Open_Quick_Popup_Window_V18|I;Search [Ctrl+K]|MACRO:Quick_Search_Anywhere_V18|S;Demand View|SHEET:Demand_View|W;Bay Seq LIFO|MACRO:Build_Loading_Sequence_Manifest_V18|I;A4 Print|MACRO:Print_Demand_A4_Menu_V18|A;Rule 55 Challan|MACRO:Print_Delivery_Challan_V18|B;A5 Challan|MACRO:Print_A5_Gate_Challan_V18|BL;Apply & Sync|MACRO:Apply_All_Logic_And_Sync_Everything|G;Audit|MACRO:Run_Daily_Audit_Health_Check_V18|R;T-Code [F9]|MACRO:Open_SAP_TCode_Search_V18|F2", ";")
    End Select

    xPos = wsIn.Range("D2").Left + 4: yTop = wsIn.Rows(2).Top + 3
    bW = (wsIn.Range("D2:R2").Width - 8 - UBound(cmdArr) * 4) / (UBound(cmdArr) + 1)
    If bW > 98 Then bW = 98
    For i = 0 To UBound(cmdArr)
        pts = Split(cmdArr(i), "|"): StyleToPaletteV18 pts(2), bgH, bdH, fgH
        MakeBtnV18 wsIn, "GD_RIB_CMD_" & i, pts(0), xPos, yTop, bW, 21, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", pts(1), 0.16, False
        xPos = xPos + bW + 4
    Next i
    Call Render_Ditto_DateBar_V18(wsIn)
End Sub

' 24. INTERACTIVE ROW & COLUMN AUTO-FIT / FLEXIBILITY ON ACTIVE SHEET
Public Sub Quick_Grid_AutoFit_And_Flex()
    Dim ws As Worksheet, rHt As String, canFlex As Boolean, cIdx As Long, lastC As Long, prevCalc As Long
    Set ws = ActiveSheet
    rHt = SafeInputBoxV18("Active Sheet (" & ws.Name & ") Row Height enter karein (19 to 48 pt, ya blank for AutoFit):", "Grid Row & Col Flexibility", "26", canFlex)
    If canFlex Then Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrFlex
    ws.Cells.WrapText = True
    lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastC < 8 Then lastC = 12
    ws.Range(ws.Columns(1), ws.Columns(lastC)).EntireColumn.AutoFit
    For cIdx = 1 To lastC
        If ws.Columns(cIdx).ColumnWidth < 40 Then
            ws.Columns(cIdx).ColumnWidth = ws.Columns(cIdx).ColumnWidth + 2.5
        End If
    Next cIdx

    If Trim(rHt) = "" Then
        ws.Cells.EntireRow.AutoFit
    Else
        Dim hVal As Double
        hVal = Val(Trim(rHt))
        If hVal < 18 Then hVal = 20
        If hVal > 60 Then hVal = 60
        Dim lastR As Long
        lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If lastR < 20 Then lastR = 20
        ws.Range("2:" & lastR).RowHeight = hVal
    End If
ErrFlex:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Active sheet columns & row height cleanly adjust ho gayi hain!", vbInformation, "Grid Flex Applied"
End Sub
`;

export const THISWORKBOOK_APP_EVENT_VBA = `'====================================================================
' WORKBOOK APP-MODE & RIBBON SAFETY HANDLER (Paste in ThisWorkbook)
'====================================================================
Option Explicit

Private Sub BindAppShortcutsV18()
    On Error Resume Next
    Application.OnKey "^{RETURN}", "Run_Demand_In_Typed_Sequence"
    Application.OnKey "^{ENTER}", "Run_Demand_In_Typed_Sequence"
    Application.OnKey "^e", "Express_One_Line_Entry_V18"
    Application.OnKey "^k", "Quick_Search_Anywhere_V18"
    Application.OnKey "^m", "Clone_Active_Demand_To_New_Truck_V18"
    Application.OnKey "^q", "GoToQuickInputV18"
    Application.OnKey "^+e", "ToggleAppExcelViewV18"
    Application.OnKey "^+f", "Quick_Grid_AutoFit_And_Flex"
    Application.OnKey "%w", "Paste_WhatsApp_To_QuickInput_V18"
    Application.OnKey "{F1}", "Show_User_Guide_Complete_V18"
    Application.OnKey "{F4}", "Open_Quick_Popup_Window_V18"
    Application.OnKey "{F8}", "Cycle_App_Sap_Excel_ModeV18"
    Application.OnKey "{F9}", "Open_SAP_TCode_Search_V18"
    On Error GoTo 0
End Sub

Private Sub UnbindAppShortcutsV18()
    On Error Resume Next
    Application.OnKey "^{RETURN}"
    Application.OnKey "^{ENTER}"
    Application.OnKey "^e"
    Application.OnKey "^k"
    Application.OnKey "^m"
    Application.OnKey "^q"
    Application.OnKey "^+e"
    Application.OnKey "^+f"
    Application.OnKey "%w"
    Application.OnKey "{F1}"
    Application.OnKey "{F4}"
    Application.OnKey "{F8}"
    Application.OnKey "{F9}"
    On Error GoTo 0
End Sub

Private Sub Workbook_Open()
    On Error Resume Next
    BindAppShortcutsV18
    ThisWorkbook.Worksheets("Quick_Input").Activate
    Dim m As String
    m = UCase(Trim(CStr(ThisWorkbook.Worksheets("Quick_Input").Range("A30").Value)))
    If m <> "EXCEL" And m <> "SAP" Then m = "STANDARD"
    Application.Run "Switch_App_View_ModeV18", m
    On Error GoTo 0
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    On Error Resume Next
    Application.Run "SyncActiveSheetAppShellV18", True
    Application.Run "FitSheetForCurrentScreenV18", Sh, False
    On Error GoTo 0
End Sub

Private Sub Workbook_Activate()
    On Error Resume Next
    BindAppShortcutsV18
    Dim m As String
    m = UCase(Trim(CStr(ThisWorkbook.Worksheets("Quick_Input").Range("A30").Value)))
    If m <> "EXCEL" And m <> "SAP" Then m = "STANDARD"
    Application.Run "ApplyChromeModeV18", (m <> "EXCEL")
    On Error GoTo 0
End Sub

Private Sub Workbook_Deactivate()
    On Error Resume Next
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
    Application.DisplayFormulaBar = True
    Application.DisplayStatusBar = True
    UnbindAppShortcutsV18
    On Error GoTo 0
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
    Application.DisplayFormulaBar = True
    Application.DisplayStatusBar = True
    UnbindAppShortcutsV18
    On Error GoTo 0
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
]);

const MOD2_PROCEDURES = new Set([
  'Backup_Demand_Archive',
  'Export_SAP_Punch_List',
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

function patchCancelSafetyAndSpeedV18(code: string): string {
  let out = code;

  // A. Fast layout & cached PageSetup (eliminates 5-15s lag on every macro run)
  out = out.replace(
    /Private Sub ApplySheetLayoutAndPrintV16\(ByVal ws As Worksheet, ByVal sheetKey As String, ByVal vehCol As Long, ByVal minRowHeight As Double\)[\s\S]*?\nEnd Sub/,
    `Public Sub ApplySheetLayoutAndPrintV16(ByVal ws As Worksheet, ByVal sheetKey As String, ByVal vehCol As Long, ByVal minRowHeight As Double)
    Call FastSheetLayoutAndPrintV18(ws, sheetKey, vehCol, minRowHeight)
End Sub`
  );

  // B. Cancel-safe InputBox replacements (Cancel never confuses blank OK or throws Type Mismatch)
  out = out.replace(
    `    Dim retryAns As VbMsgBoxResult`,
    `    Dim retryAns As VbMsgBoxResult\n    Dim canSrch As Boolean, canCh As Boolean, canAllM As Boolean`
  );
  out = out.replace(
    `        searchKey = UCase(Trim(InputBox( _
            "Total Saved Demands: " & demOrder.Count & vbCrLf & _
            "Unique Colour Code (jaise CLR-001), Gaadi No, Route, Demand ID, ya Date se search karein, ya sabhi ke liye BLANK chhod kar OK dabayein:", _
            "Search Saved Demand (Colour Code / Gaadi / ID)", "")))`,
    `        searchKey = UCase(Trim(SafeInputBoxV18( _
            "Total Saved Demands: " & demOrder.Count & vbCrLf & _
            "Unique Colour Code (jaise CLR-001), Gaadi No, Route, Demand ID, ya Date se search karein, ya sabhi ke liye BLANK chhod kar OK dabayein:", _
            "Search Saved Demand (Colour Code / Gaadi / ID)", "", canSrch)))
        If canSrch Then Exit Sub`
  );
  out = out.replace(
    `        choiceStr = UCase(Trim(InputBox( _
            menuText & vbCrLf & _
            "• Ek demand ke liye Number (1-" & showNo & "), Colour Code, ya Demand ID likhein" & vbCrLf & _
            "• Kisi gaadi ke SAARE demands ke liye Gaadi No likhein" & vbCrLf & _
            "• Sabhi demands ke liye ALL likhein:", _
            "Demand Preview Chunein", CStr(showNo))))

        If choiceStr = "" Then Exit Sub`,
    `        choiceStr = UCase(Trim(SafeInputBoxV18( _
            menuText & vbCrLf & _
            "- Ek demand ke liye Number (1-" & showNo & "), Colour Code, ya Demand ID likhein" & vbCrLf & _
            "- Kisi gaadi ke SAARE demands ke liye Gaadi No likhein" & vbCrLf & _
            "- Sabhi demands ke liye ALL likhein:", _
            "Demand Preview Chunein", CStr(showNo), canCh)))

        If canCh Or choiceStr = "" Then Exit Sub`
  );
  out = out.replace(
    `            allModeStr = Trim(InputBox( _
                "ALL ke liye option chunein (" & filteredList.Count & " demands):" & vbCrLf & vbCrLf & _
                "1 = All_Demands_Merged (Sabhi demands ek saath merged)" & vbCrLf & _
                "2 = All_Demands_Individual (Har demand alag-alag block me ek hi sheet me)" & vbCrLf & _
                "3 = Dono Sheets Ek Saath (Merged + Individual dono taiyar karein)", _
                "ALL Preview Mode", "3"))

            If allModeStr = "" Then Exit Sub`,
    `            allModeStr = Trim(SafeInputBoxV18( _
                "ALL ke liye option chunein (" & filteredList.Count & " demands):" & vbCrLf & vbCrLf & _
                "1 = All_Demands_Merged (Sabhi demands ek saath merged)" & vbCrLf & _
                "2 = All_Demands_Individual (Har demand alag-alag block me ek hi sheet me)" & vbCrLf & _
                "3 = Dono Sheets Ek Saath (Merged + Individual dono taiyar karein)", _
                "ALL Preview Mode", "3", canAllM))

            If canAllM Or allModeStr = "" Then Exit Sub`
  );

  out = out.replace(
    `    targetDelId = Trim(InputBox( _
        "Jo Demand ID delete karni hai use likhein (jaise 1446_20261129_113504):", _
        "Delete Demand From Archive", defaultDelId))

    If targetDelId = "" Then Exit Sub`,
    `    Dim canDel As Boolean
    targetDelId = Trim(SafeInputBoxV18( _
        "Jo Demand ID delete karni hai use likhein (jaise 1446_20261129_113504):", _
        "Delete Demand From Archive", defaultDelId, canDel))

    If canDel Or targetDelId = "" Then Exit Sub`
  );

  out = out.replace(
    `    targetId = Trim(InputBox( _
        "Kis Demand ID ka SAP OBD / Billing punch mark karna hai?", _
        "Demand ID For SAP OBD", defaultId))
    If targetId = "" Then Exit Sub

    obdNo = Trim(InputBox( _
        "SAP OBD / Billing Number likhein (optional, ya Punched mark ke liye OK dabayein):", _
        "SAP OBD / Billing No", ""))`,
    `    Dim canObdId As Boolean, canObdNo As Boolean
    targetId = Trim(SafeInputBoxV18( _
        "Kis Demand ID ka SAP OBD / Billing punch mark karna hai?", _
        "Demand ID For SAP OBD", defaultId, canObdId))
    If canObdId Or targetId = "" Then Exit Sub

    obdNo = Trim(SafeInputBoxV18( _
        "SAP OBD / Billing Number likhein (optional, ya Punched mark ke liye OK dabayein):", _
        "SAP OBD / Billing No", "", canObdNo))
    If canObdNo Then Exit Sub`
  );

  // C. Support Optional Backdate (F26) + Stay-on-Quick_Input (A31 = STAY_DRAFT) + Fast VBA safety in Run_Demand_In_Typed_Sequence
  out = out.replace(
    `    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    runStamp = Now`,
    `    Dim prevCalcRun As Long, f26Txt As String, afterModeV18 As String, pDt As Variant
    Call BeginFastVbaV18(prevCalcRun)
    On Error GoTo ErrRunDemV18

    runStamp = Now
    f26Txt = Trim(CStr(wsIn.Range("F26").Value))
    If f26Txt <> "" Then
        If IsDate(wsIn.Range("F26").Value) Then
            runStamp = CDate(wsIn.Range("F26").Value) + TimeValue(Now)
        Else
            pDt = Split(Replace(Replace(f26Txt, "-", "."), "/", "."), ".")
            If UBound(pDt) = 2 And IsNumeric(pDt(0)) And IsNumeric(pDt(1)) And IsNumeric(pDt(2)) Then
                On Error Resume Next
                runStamp = DateSerial(CLng(pDt(2)), CLng(pDt(1)), CLng(pDt(0))) + TimeValue(Now)
                On Error GoTo ErrRunDemV18
            End If
        End If
    End If
    afterModeV18 = UCase(Trim(CStr(wsIn.Range("A31").Value)))`
  );

  out = out.replace(
    `    Application.Calculation = xlCalculationAutomatic
    wsView.Activate
    Application.ScreenUpdating = True

    MsgBox "Demand_View taiyar aur save ho gayi!" & vbCrLf & _
           "Gaadi: " & vehNo & " | Route: " & IIf(routeFilter = "", "All", routeFilter) & vbCrLf & _
           "Demand ID: " & demandId & " | Unique Colour Code: " & colorCode & vbCrLf & _
           "All_Demands_Merged & All_Demands_Individual auto-update ho gaye!" & vbCrLf & _
           "2+ Sales Order Alert Rows: " & multiSoRows & vbCrLf & _
           "Over Open Qty Alerts: " & overQtyCells, vbInformation, "Demand Ready"`,
    `    Call EndFastVbaV18(prevCalcRun)
    If afterModeV18 = "STAY_DRAFT" Then
        wsIn.Range("R6").Value = "Saved: " & colorCode
        wsIn.Range("F13").Value = ""
        wsIn.Range("F14").Value = ""
        wsIn.Range("F25").Value = ""
        wsIn.Activate
        wsIn.Range("F13").Select
        MsgBox "Demand Save ho gayi (Stay on Quick Input mode)!" & vbCrLf & _
               "Gaadi: " & vehNo & " | ID: " & demandId & " | Colour: " & colorCode, vbInformation, "Demand Saved"
    Else
        wsView.Activate
        MsgBox "Demand_View taiyar aur save ho gayi!" & vbCrLf & _
               "Gaadi: " & vehNo & " | Route: " & IIf(routeFilter = "", "All", routeFilter) & vbCrLf & _
               "Demand ID: " & demandId & " | Unique Colour Code: " & colorCode & vbCrLf & _
               "All_Demands_Merged & All_Demands_Individual & Row-Wise auto-update ho gaye!" & vbCrLf & _
               "2+ Sales Order Alert Rows: " & multiSoRows & vbCrLf & _
               "Over Open Qty Alerts: " & overQtyCells, vbInformation, "Demand Ready"
    End If
    Exit Sub
ErrRunDemV18:
    Call EndFastVbaV18(prevCalcRun)
    MsgBox "Generate Demand me error aaya: " & Err.Description, vbExclamation, "Demand Error"`
  );

  // D. Also turn off EnableEvents during heavy batch sheets (Apply & Sync, Save, Delete)
  out = out.replace(
    `    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo ErrHandler`,
    `    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    On Error GoTo ErrHandler`
  );
  out = out.replace(
    `    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "Saara logic aur sync complete ho gaya!"`,
    `    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "Saara logic aur sync complete ho gaya!"`
  );
  out = out.replace(
    `ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Apply & Sync me error aaya: "`,
    `ErrHandler:
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Apply & Sync me error aaya: "`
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
        Case "ROUTE_SUMMARY", "FG_STOCK_MASTER", "PENDING_ROUTE_SUMMARY"
            ws.Tab.Color = RGB(2, 132, 199)
        Case "PENDING_PLANT_SUMMARY", "ORDER_PRODUCTION_PLAN", "MIS_EXECUTIVE_SUMMARY"
            ws.Tab.Color = RGB(33, 115, 70)
        Case "FREIGHT_SETTLEMENT_LEDGER", "360_FULL_RECONCILIATION"
            ws.Tab.Color = RGB(67, 56, 202)`
  );

  // 4. Replace entire Setup_Demand_System with crisp App-Parity Emerald Card + 25 Colorful Shape Buttons
  const setupStart = upgraded.indexOf('Sub Setup_Demand_System()');
  const setupEnd = upgraded.indexOf('\nEnd Sub', setupStart);
  if (setupStart !== -1 && setupEnd !== -1) {
    upgraded =
      upgraded.slice(0, setupStart) +
      V18_SETUP_DEMAND_SYSTEM_FULL +
      upgraded.slice(setupEnd + '\nEnd Sub'.length);
  }

  // 4b. Upgrade DeleteAllButtonsV16 to remove legacy Buttons and GD_BTN_ / GD_RIB_ / GD_SIDE_ Shapes
  upgraded = upgraded.replace(
    `Private Sub DeleteAllButtonsV16(ByVal ws As Worksheet)
    Dim i As Long
    For i = ws.Buttons.Count To 1 Step -1
        ws.Buttons(i).Delete
    Next i
End Sub`,
    `Private Sub DeleteAllButtonsV16(ByVal ws As Worksheet)
    Dim i As Long, sNm As String
    On Error Resume Next
    For i = ws.Buttons.Count To 1 Step -1
        ws.Buttons(i).Delete
    Next i
    For i = ws.Shapes.Count To 1 Step -1
        sNm = UCase(ws.Shapes(i).Name)
        If Left(sNm, 7) = "GD_BTN_" Or Left(sNm, 7) = "GD_RIB_" Or Left(sNm, 8) = "GD_SIDE_" Or Trim(ws.Shapes(i).OnAction) <> "" Then
            ws.Shapes(i).Delete
        End If
    Next i
    On Error GoTo 0
End Sub`
  );

  // 4c. Patch Quick_Input entry references (B1->F13, B2->F14, B3->F15) & Shapes.Count check
  upgraded = upgraded
    .replace(
      'MsgBox "\'Quick_Input\' sheet bana di gayi hai. B1 me Gaadi No, B2 me Parties, aur B3 me Route (optional) bhar kar dubara click karein.", vbInformation, "Quick Input Ready"',
      'MsgBox "\'Quick_Input\' sheet bana di gayi hai. F13 me Gaadi No, F14 me Parties, aur F15 me Route (optional) bhar kar dubara click karein.", vbInformation, "Quick Input Ready"'
    )
    .replace('If wsIn.Buttons.Count < 12 Then', 'If wsIn.Shapes.Count < 12 Then')
    .replace('vehNo = UCase(Trim(CStr(wsIn.Range("B1").Value)))', 'vehNo = UCase(Trim(CStr(wsIn.Range("F13").Value)))')
    .replace('rawParties = Trim(CStr(wsIn.Range("B2").Value))', 'rawParties = Trim(CStr(wsIn.Range("F14").Value))')
    .replace('routeFilter = Trim(CStr(wsIn.Range("B3").Value))', 'routeFilter = Trim(CStr(wsIn.Range("F15").Value))')
    .replace(
      'If vehNo = "" Then wsIn.Range("B1").Select Else wsIn.Range("B2").Select',
      'If vehNo = "" Then wsIn.Range("F13").Select Else wsIn.Range("F14").Select'
    )
    .replace(
      'MsgBox "Kripya B1 me Gaadi Number aur B2 me Agency No / DR Code likhein (B3 me Route optional hai).", vbExclamation, "Missing Input"',
      'MsgBox "Kripya F13 me Gaadi Number aur F14 me Agency No / DR Code likhein (F15 me Route optional hai).", vbExclamation, "Missing Input"'
    )
    .replace(
      '              "Kya aap agli gaadi ke liye Quick_Input (B1:B3) ko clear karna chahte hain?", _',
      '              "Kya aap agli gaadi ke liye Quick_Input (F13:F15) ko clear karna chahte hain?", _'
    )
    .replace(
      `            wsIn.Range("B1:B3").ClearContents
            wsIn.Activate
            wsIn.Range("B1").Select`,
      `            wsIn.Range("F13").Value = ""
            wsIn.Range("F14").Value = ""
            wsIn.Range("F15").Value = ""
            wsIn.Activate
            wsIn.Range("F13").Select`
    );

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

  // 8. Patch Speed Engine, Cached PageSetup, SafeInputBox Cancel Safety & F26/A31 Parity
  upgraded = patchCancelSafetyAndSpeedV18(upgraded);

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

const V18_MATRIX_PREVIEW_MOD5 = `
'====================================================================
' GAADIDISPATCH V18 - PRE-DEMAND DR COLOUR & MATRIX PREVIEW (MOD 5)
'====================================================================

Public Sub GetDrGroupPaletteV18(ByVal seqIdx As Long, ByRef fillColor As Long, ByRef hdrColor As Long, ByRef txtColor As Long)
    Dim idx As Long
    idx = ((seqIdx - 1) Mod 8)
    Select Case idx
        Case 0: fillColor = RGB(239, 246, 255): hdrColor = RGB(219, 234, 254): txtColor = RGB(30, 58, 138)
        Case 1: fillColor = RGB(236, 253, 245): hdrColor = RGB(209, 250, 229): txtColor = RGB(6, 95, 70)
        Case 2: fillColor = RGB(238, 242, 255): hdrColor = RGB(224, 231, 255): txtColor = RGB(55, 48, 163)
        Case 3: fillColor = RGB(255, 251, 235): hdrColor = RGB(254, 243, 199): txtColor = RGB(146, 64, 14)
        Case 4: fillColor = RGB(255, 241, 242): hdrColor = RGB(255, 228, 230): txtColor = RGB(159, 18, 57)
        Case 5: fillColor = RGB(240, 253, 250): hdrColor = RGB(204, 251, 241): txtColor = RGB(17, 94, 89)
        Case 6: fillColor = RGB(255, 247, 237): hdrColor = RGB(255, 237, 213): txtColor = RGB(154, 52, 18)
        Case Else: fillColor = RGB(241, 245, 249): hdrColor = RGB(226, 232, 240): txtColor = RGB(30, 41, 59)
    End Select
End Sub

Public Sub Attach_PreDemand_Matrix_BtnV18(ByVal wsIn As Worksheet)
    On Error Resume Next
    wsIn.Shapes("GD_BTN_MTX_PRE").Delete
    MakeBtnV18 wsIn, "GD_BTN_MTX_PRE", "Refresh Matrix Preview", _
        wsIn.Range("Q5").Left + 4, wsIn.Rows(5).Top + 3, wsIn.Range("Q5:R5").Width - 8, 22, _
        HexToRgbV18("EEF2FF"), HexToRgbV18("6366F1"), HexToRgbV18("3730A3"), _
        "Refresh_PreDemand_Matrix_Preview", "", 0.18, False
    On Error GoTo 0
End Sub

Public Sub Refresh_PreDemand_Matrix_Preview()
    Dim wb As Workbook, wsIn As Worksheet, wsClean As Worksheet, wsArch As Worksheet
    Dim rawParties As String, routeFilter As String, vehNo As String
    Dim tokens As Collection, tok As Variant
    Dim colSO As Long, colDR As Long, colParty As Long, colRoute As Long
    Dim colAg As Long, colCode As Long, colDesc As Long, colOpen As Long, colPosAA As Long
    Dim lastClean As Long, lastCol As Long, r As Long
    Dim dictPlanned As Object, dictGrp As Object, dictSku As Object, dictMatCell As Object
    Dim grpOrder As Collection, skuOrder As Collection
    Dim grpSeq As Object
    Dim outRows() As Variant, outSeq() As Long
    Dim rowCnt As Long, seqCounter As Long
    Dim drVal As String, altDrVal As String, agVal As String, soVal As String
    Dim partyVal As String, rtVal As String, pCode As String, pDesc As String, posVal As String
    Dim rawOpen As Double, alreadyQ As Double, availQ As Double
    Dim planKey As String, kRaw As String, kClean As String, kDigits As String
    Dim i As Long, gIdx As Long, sIdx As Long, c As Long, outR As Long, totR As Long
    Dim fillClr As Long, hdrClr As Long, txtClr As Long
    Dim mtxStartR As Long, mtxHdrR As Long, firstMtxR As Long, lastMtxR As Long, mtxFootR As Long, endCol As Long
    Dim firstLet As String, lastLet As String, totLet As String, colLet As String
    Dim cellKey As String, grpKey As String, skuKey As String, gInfo As Variant

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Quick_Input") Or Not SheetExistsV16(wb, "Cleaned_Data") Then
        MsgBox "Quick_Input aur Cleaned_Data sheets ready hone chahiye.", vbExclamation, "Matrix Preview"
        Exit Sub
    End If

    Set wsIn = wb.Worksheets("Quick_Input")
    Set wsClean = wb.Worksheets("Cleaned_Data")
    Set wsArch = EnsureArchiveSheetV16(wb)

    vehNo = UCase(Trim(CStr(wsIn.Range("F13").Value)))
    rawParties = Trim(CStr(wsIn.Range("F14").Value))
    routeFilter = Trim(CStr(wsIn.Range("F15").Value))

    Set tokens = TokenizeInSequenceV16(rawParties)
    If tokens.Count = 0 Then
        MsgBox "Pehle F14 me DR Code / Agency No (space ya comma se) likhein, phir Matrix Preview chalayein.", vbInformation, "Missing DR / Agency"
        wsIn.Range("F14").Select
        Exit Sub
    End If

    Dim prevCalc As Long
    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrHandler

    lastCol = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column
    lastClean = wsClean.Cells(wsClean.Rows.Count, 1).End(xlUp).Row
    If lastClean < wsClean.Cells(wsClean.Rows.Count, 2).End(xlUp).Row Then
        lastClean = wsClean.Cells(wsClean.Rows.Count, 2).End(xlUp).Row
    End If

    colSO = FindColV16(wsClean, "Sales Document", 1)
    colDR = FindColV16(wsClean, "DR Code", 2)
    colParty = FindColV16(wsClean, "Sold-to Party Name", 3)
    colRoute = FindColV16(wsClean, "Route Description", 4)
    colAg = FindColV16(wsClean, "Agency", 5)
    colCode = FindColV16(wsClean, "Material", 6)
    colDesc = FindColV16(wsClean, "Material Description", 7)
    colOpen = FindColV16(wsClean, "Open Quantity", 8)
    colPosAA = FindPosOrAAColV17(wsClean)

    Set dictPlanned = BuildPlannedQtyMapV16(wsArch)
    Set dictGrp = CreateObject("Scripting.Dictionary")
    Set dictSku = CreateObject("Scripting.Dictionary")
    Set dictMatCell = CreateObject("Scripting.Dictionary")
    Set grpSeq = CreateObject("Scripting.Dictionary")
    Set grpOrder = New Collection
    Set skuOrder = New Collection

    ReDim outRows(1 To 400, 1 To 7)
    ReDim outSeq(1 To 400)
    rowCnt = 0
    seqCounter = 0

    For Each tok In tokens
        kRaw = UCase(Trim(CStr(tok)))
        kClean = Replace(Replace(kRaw, " ", ""), "-", "")
        kDigits = ExtractDigitsV16(kClean)
        For r = 2 To lastClean
            drVal = UCase(Trim(CStr(wsClean.Cells(r, colDR).Value)))
            altDrVal = ResolveCleanCellDrV17(wsClean, r, colDR, colPosAA, lastCol)
            agVal = UCase(Trim(CStr(wsClean.Cells(r, colAg).Value)))
            soVal = UCase(Trim(CStr(wsClean.Cells(r, colSO).Value)))
            partyVal = ResolveCleanCellPartyV17(wsClean, r, colParty, lastCol)
            rtVal = Trim(CStr(wsClean.Cells(r, colRoute).Value))
            posVal = IIf(colPosAA > 0, Trim(CStr(wsClean.Cells(r, colPosAA).Value)), "")

            If MatchesPartyTokenV16(drVal, agVal, soVal, partyVal, kRaw, kClean, kDigits, posVal, altDrVal) Then
                If RouteMatchesV16(rtVal, routeFilter) Then
                    pCode = Trim(CStr(wsClean.Cells(r, colCode).Value))
                    pDesc = Trim(CStr(wsClean.Cells(r, colDesc).Value))
                    If pDesc = "" Then pDesc = pCode
                    rawOpen = Val(wsClean.Cells(r, colOpen).Value)
                    planKey = altDrVal & "||" & soVal & "||" & UCase(pCode)
                    alreadyQ = IIf(dictPlanned.Exists(planKey), CDbl(dictPlanned(planKey)), 0#)
                    availQ = rawOpen - alreadyQ
                    If availQ > 0 And rowCnt < 400 Then
                        grpKey = UCase(Trim(IIf(altDrVal <> "", altDrVal, partyVal)))
                        If Not grpSeq.Exists(grpKey) Then
                            seqCounter = seqCounter + 1
                            grpSeq(grpKey) = seqCounter
                            dictGrp(grpKey) = Array(seqCounter, altDrVal, partyVal)
                            grpOrder.Add grpKey
                        End If
                        gIdx = CLng(grpSeq(grpKey))
                        rowCnt = rowCnt + 1
                        outSeq(rowCnt) = gIdx
                        outRows(rowCnt, 1) = rowCnt
                        outRows(rowCnt, 2) = "#" & gIdx & " " & altDrVal
                        outRows(rowCnt, 3) = partyVal
                        outRows(rowCnt, 4) = rtVal
                        outRows(rowCnt, 5) = pCode
                        outRows(rowCnt, 6) = pDesc
                        outRows(rowCnt, 7) = availQ

                        skuKey = UCase(Trim(IIf(pCode <> "", pCode, pDesc)))
                        If Not dictSku.Exists(skuKey) Then
                            dictSku(skuKey) = pDesc
                            skuOrder.Add skuKey
                        End If
                        cellKey = skuKey & "||" & grpKey
                        dictMatCell(cellKey) = IIf(dictMatCell.Exists(cellKey), CDbl(dictMatCell(cellKey)), 0#) + availQ
                    End If
                End If
            End If
        Next r
    Next tok

    ' Clear old right card preview & matrix grid cleanly
    wsIn.Range("L8:Z600").Clear

    If rowCnt = 0 Then
        wsIn.Range("L8:R10").Merge
        wsIn.Range("L8").Value = "Koi open order is DR / Agency sequence me nahi mila (ya sab already planned hain)."
        wsIn.Range("L8").HorizontalAlignment = xlCenter
        wsIn.Range("L8").VerticalAlignment = xlCenter
        wsIn.Range("L8").Font.Italic = True
        wsIn.Range("O6").Formula = "=0"
        Call EndFastVbaV18(prevCalc)
        Exit Sub
    End If

    For i = 1 To rowCnt
        outR = 7 + i
        GetDrGroupPaletteV18 outSeq(i), fillClr, hdrClr, txtClr
        For c = 1 To 7
            With wsIn.Cells(outR, 11 + c)
                .Value = outRows(i, c)
                .Interior.Color = IIf(c = 2, hdrClr, fillClr)
                .Font.Name = "Calibri": .Font.Size = 9.5
                .Font.Bold = (c = 2 Or c = 7)
                .Font.Color = IIf(c = 2, txtClr, RGB(15, 23, 42))
                .WrapText = True
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
                If c = 1 Or c = 7 Then .HorizontalAlignment = xlRight Else .HorizontalAlignment = xlLeft
                If c = 7 Then .NumberFormat = "#,##0"
            End With
        Next c
        wsIn.Rows(outR).AutoFit
        If wsIn.Rows(outR).RowHeight < 22 Then
            wsIn.Rows(outR).RowHeight = 22
        ElseIf wsIn.Rows(outR).RowHeight > 52 Then
            wsIn.Rows(outR).RowHeight = 52
        Else
            wsIn.Rows(outR).RowHeight = wsIn.Rows(outR).RowHeight + 3
        End If
    Next i

    totR = 8 + rowCnt
    wsIn.Rows(totR).RowHeight = 24
    wsIn.Cells(totR, 14).Value = "PREVIEW TOTAL"
    wsIn.Cells(totR, 18).Formula = "=SUM(R8:R" & (totR - 1) & ")"
    wsIn.Cells(totR, 18).NumberFormat = "#,##0"
    With wsIn.Range(wsIn.Cells(totR, 12), wsIn.Cells(totR, 18))
        .Interior.Color = RGB(238, 242, 255)
        .Font.Name = "Calibri": .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(55, 48, 163)
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(199, 210, 254)
        .VerticalAlignment = xlCenter
    End With
    wsIn.Cells(totR, 18).HorizontalAlignment = xlRight
    wsIn.Range("O6").Formula = "=IFERROR(SUM(R8:R" & (totR - 1) & "),0)"
    wsIn.Range("R6").Value = rowCnt & " lines"

    ' Agency x SKU Matrix Preview directly below PREVIEW TOTAL
    mtxStartR = totR + 2
    endCol = 12 + grpOrder.Count + 1
    wsIn.Rows(mtxStartR).RowHeight = 24
    wsIn.Range(wsIn.Cells(mtxStartR, 12), wsIn.Cells(mtxStartR, endCol)).Merge
    wsIn.Cells(mtxStartR, 12).Value = "Pre-Demand Agency x SKU Matrix (" & skuOrder.Count & " SKUs x " & grpOrder.Count & " Agencies)"
    With wsIn.Cells(mtxStartR, 12)
        .Interior.Color = RGB(15, 23, 42): .Font.Name = "Calibri": .Font.Size = 10
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .IndentLevel = 1: .VerticalAlignment = xlCenter
    End With

    mtxHdrR = mtxStartR + 1
    wsIn.Rows(mtxHdrR).RowHeight = 28
    wsIn.Cells(mtxHdrR, 12).Value = "SKU / Product"
    With wsIn.Cells(mtxHdrR, 12)
        .Interior.Color = RGB(241, 245, 249): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True
        .WrapText = True: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
    End With

    For gIdx = 1 To grpOrder.Count
        grpKey = CStr(grpOrder(gIdx))
        gInfo = dictGrp(grpKey)
        GetDrGroupPaletteV18 CLng(gInfo(0)), fillClr, hdrClr, txtClr
        With wsIn.Cells(mtxHdrR, 12 + gIdx)
            .Value = "#" & gInfo(0) & " " & CStr(gInfo(1)) & " - " & Left(CStr(gInfo(2)), 14)
            .Interior.Color = hdrClr: .Font.Name = "Calibri": .Font.Size = 9: .Font.Bold = True: .Font.Color = txtClr
            .WrapText = True: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
        End With
        If 12 + gIdx > 18 Then wsIn.Columns(12 + gIdx).ColumnWidth = 16
    Next gIdx

    With wsIn.Cells(mtxHdrR, endCol)
        .Value = "SKU Total"
        .Interior.Color = RGB(241, 245, 249): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(30, 58, 138)
        .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
    End With
    If endCol > 18 Then wsIn.Columns(endCol).ColumnWidth = 14.5
    wsIn.Rows(mtxHdrR).AutoFit
    If wsIn.Rows(mtxHdrR).RowHeight < 28 Then wsIn.Rows(mtxHdrR).RowHeight = 28

    firstMtxR = mtxHdrR + 1
    firstLet = Split(wsIn.Cells(1, 13).Address(True, False), "$")(0)
    lastLet = Split(wsIn.Cells(1, 12 + grpOrder.Count).Address(True, False), "$")(0)
    totLet = Split(wsIn.Cells(1, endCol).Address(True, False), "$")(0)

    For sIdx = 1 To skuOrder.Count
        outR = mtxHdrR + sIdx
        skuKey = CStr(skuOrder(sIdx))
        With wsIn.Cells(outR, 12)
            .Value = CStr(dictSku(skuKey))
            .Interior.Color = RGB(255, 255, 255): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True
            .WrapText = True: .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
        End With
        For gIdx = 1 To grpOrder.Count
            grpKey = CStr(grpOrder(gIdx))
            gInfo = dictGrp(grpKey)
            GetDrGroupPaletteV18 CLng(gInfo(0)), fillClr, hdrClr, txtClr
            cellKey = skuKey & "||" & grpKey
            availQ = IIf(dictMatCell.Exists(cellKey), CDbl(dictMatCell(cellKey)), 0#)
            With wsIn.Cells(outR, 12 + gIdx)
                .Value = availQ
                .Interior.Color = IIf(availQ > 0, fillClr, RGB(255, 255, 255))
                .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = (availQ > 0)
                .Font.Color = IIf(availQ > 0, RGB(15, 23, 42), RGB(148, 163, 184))
                .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter: .NumberFormat = "#,##0"
                .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
            End With
        Next gIdx
        With wsIn.Cells(outR, endCol)
            .Formula = "=SUM(" & firstLet & outR & ":" & lastLet & outR & ")"
            .Interior.Color = RGB(248, 250, 252): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True: .Font.Color = RGB(30, 58, 138)
            .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter: .NumberFormat = "#,##0"
            .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
        End With
        wsIn.Rows(outR).AutoFit
        If wsIn.Rows(outR).RowHeight < 22 Then wsIn.Rows(outR).RowHeight = 22 Else wsIn.Rows(outR).RowHeight = wsIn.Rows(outR).RowHeight + 2
    Next sIdx

    lastMtxR = mtxHdrR + skuOrder.Count
    mtxFootR = lastMtxR + 1
    wsIn.Rows(mtxFootR).RowHeight = 24
    With wsIn.Cells(mtxFootR, 12)
        .Value = "Agency Total"
        .Interior.Color = RGB(241, 245, 249): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
    End With
    For gIdx = 1 To grpOrder.Count
        colLet = Split(wsIn.Cells(1, 12 + gIdx).Address(True, False), "$")(0)
        With wsIn.Cells(mtxFootR, 12 + gIdx)
            .Formula = "=SUM(" & colLet & firstMtxR & ":" & colLet & lastMtxR & ")"
            .Interior.Color = RGB(241, 245, 249): .Font.Name = "Calibri": .Font.Size = 9.5: .Font.Bold = True
            .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter: .NumberFormat = "#,##0"
            .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(203, 213, 225)
        End With
    Next gIdx
    With wsIn.Cells(mtxFootR, endCol)
        .Formula = "=SUM(" & totLet & firstMtxR & ":" & totLet & lastMtxR & ")"
        .Interior.Color = RGB(238, 242, 255): .Font.Name = "Calibri": .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(55, 48, 163)
        .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter: .NumberFormat = "#,##0"
        .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: .Borders.Color = RGB(199, 210, 254)
    End With

    Call Render_Agency_Short_Breakdown_V18(wsIn, grpOrder, dictGrp, skuOrder, dictSku, dictMatCell, mtxFootR + 2)
    If Not gFittedSheetsV18 Is Nothing Then
        If gFittedSheetsV18.Exists("QUICK_INPUT") Then gFittedSheetsV18.Remove "QUICK_INPUT"
    End If
    Call FitSheetForCurrentScreenV18(wsIn, False)
    Call EndFastVbaV18(prevCalc)
    Exit Sub

ErrHandler:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Matrix Preview error: " & Err.Description, vbExclamation, "Matrix Preview"
End Sub

'====================================================================
' GAADIDISPATCH V18 - 3-MODE STANDALONE APP SHELL + SAP FIORI + T-CODE
' (Housed in Mod5 so Mod1..Mod4 remain well under Excel 64 KB limit)
'====================================================================

Public Sub ApplyChromeModeV18(ByVal hideAll As Boolean, Optional ByVal forceApply As Boolean = False)
    Dim stKey As String
    stKey = IIf(hideAll, "HIDE", "SHOW")
    If (Not forceApply) And gLastChromeStateV18 = stKey Then Exit Sub
    gLastChromeStateV18 = stKey
    On Error Resume Next
    If hideAll Then
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", False)"
        Application.DisplayFormulaBar = False
        Application.DisplayStatusBar = False
        With ActiveWindow
            .DisplayHeadings = False
            .DisplayGridlines = False
            .DisplayWorkbookTabs = False
            .DisplayHorizontalScrollBar = True
            .DisplayVerticalScrollBar = True
        End With
    Else
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
        Application.DisplayFormulaBar = True
        Application.DisplayStatusBar = True
        With ActiveWindow
            .DisplayHeadings = True
            .DisplayGridlines = True
            .DisplayWorkbookTabs = True
            .DisplayHorizontalScrollBar = True
            .DisplayVerticalScrollBar = True
        End With
    End If
    On Error GoTo 0
End Sub

Public Sub Clear_Child_Sheet_Nav_V18(ByVal ws As Worksheet)
    Dim i As Long, nm As String
    On Error Resume Next
    For i = ws.Shapes.Count To 1 Step -1
        nm = UCase(ws.Shapes(i).Name)
        If Left(nm, 12) = "GD_CHILDNAV_" Then ws.Shapes(i).Delete
    Next i
    On Error GoTo 0
End Sub

Public Sub FitSheetForCurrentScreenV18(ByVal ws As Worksheet, Optional ByVal showMsg As Boolean = False)
    Dim lastR As Long, lastC As Long, r As Long, c As Long, prevCalc As Long
    Dim totW As Double, winW As Double, zVal As Long, startC As Long, endC As Long
    Dim maxRowsFit As Long, rHt As Double, sk As String
    If ws Is Nothing Then Exit Sub
    sk = UCase(ws.Name)
    If gFittedSheetsV18 Is Nothing Then Set gFittedSheetsV18 = CreateObject("Scripting.Dictionary")
    If (Not showMsg) And gFittedSheetsV18.Exists(sk) Then Exit Sub
    Call BeginFastVbaV18(prevCalc)
    On Error Resume Next

    If UCase(ws.Name) = "QUICK_INPUT" Then
        Dim mMode As String, isEx As Boolean
        mMode = UCase(Trim(CStr(ws.Range("A30").Value)))
        isEx = (mMode = "EXCEL")
        startC = IIf(isEx, 4, 1)
        endC = 18
        totW = 0
        For c = startC To endC
            totW = totW + ws.Columns(c).Width
        Next c
        lastR = ws.Cells(ws.Rows.Count, 12).End(xlUp).Row
        If lastR > 7 Then
            If lastR > 420 Then lastR = 420
            ws.Range(ws.Cells(8, 12), ws.Cells(lastR, 18)).WrapText = True
            For r = 8 To lastR
                ws.Rows(r).AutoFit
                rHt = ws.Rows(r).RowHeight
                If rHt < 22 Then
                    ws.Rows(r).RowHeight = 22
                ElseIf rHt > 54 Then
                    ws.Rows(r).RowHeight = 54
                Else
                    ws.Rows(r).RowHeight = rHt + 2
                End If
            Next r
        End If
        If ActiveSheet.Name = ws.Name Then
            winW = ActiveWindow.UsableWidth
            If winW > 200 And totW > 100 Then
                zVal = CLng((winW / totW) * 95)
                If zVal < 72 Then zVal = 72
                If zVal > 96 Then zVal = 96
                ActiveWindow.Zoom = zVal
            Else
                ActiveWindow.Zoom = IIf(isEx, 88, 84)
            End If
        End If
    Else
        lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        For r = 2 To 10
            If ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column > lastC Then lastC = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        Next r
        If lastC < 6 Then lastC = 10
        If lastC > 48 Then lastC = 48

        lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If lastR < ws.Cells(ws.Rows.Count, 2).End(xlUp).Row Then lastR = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
        If lastR < 2 Then lastR = 2
        maxRowsFit = IIf(lastR > 900, 900, lastR)

        ws.Rows(1).RowHeight = 64
        ws.Rows(1).VerticalAlignment = xlBottom
        ws.Rows(1).WrapText = True

        Dim isPrtSheet As Boolean
        isPrtSheet = (InStr(1, "|DELIVERY_CHALLAN_PRINT|A5_GATE_CHALLAN_PRINT|DEMAND_A4_PRINT|PARTY_DELIVERY_SLIPS|LOADING_SEQUENCE|", "|" & sk & "|") > 0)

        If maxRowsFit >= 2 Then
            ws.Range(ws.Cells(2, 1), ws.Cells(maxRowsFit, lastC)).WrapText = True
            ws.Range(ws.Cells(2, 1), ws.Cells(maxRowsFit, lastC)).VerticalAlignment = xlCenter
        End If

        ws.Range(ws.Columns(1), ws.Columns(lastC)).EntireColumn.AutoFit
        For c = 1 To lastC
            If c <= 2 And ws.Columns(c).ColumnWidth < 7 Then
                ws.Columns(c).ColumnWidth = 7.5
            ElseIf ws.Columns(c).ColumnWidth < 10.5 Then
                ws.Columns(c).ColumnWidth = 10.5
            ElseIf ws.Columns(c).ColumnWidth > 38 Then
                ws.Columns(c).ColumnWidth = 38
            Else
                ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 2.5
            End If
        Next c

        If maxRowsFit >= 2 Then
            ws.Rows("2:" & maxRowsFit).EntireRow.AutoFit
            For r = 2 To maxRowsFit
                rHt = ws.Rows(r).RowHeight
                If rHt < 20 Then
                    ws.Rows(r).RowHeight = 20
                ElseIf rHt > 56 Then
                    ws.Rows(r).RowHeight = 56
                Else
                    ws.Rows(r).RowHeight = rHt + 2
                End If
            Next r
            If isPrtSheet Then ws.Rows(2).RowHeight = 26
        End If

        If ActiveSheet.Name = ws.Name Then
            totW = 0
            For c = 1 To Application.Min(lastC, 16)
                totW = totW + ws.Columns(c).Width
            Next c
            winW = ActiveWindow.UsableWidth
            If winW > 200 And totW > 100 Then
                zVal = CLng((winW / totW) * 94)
                If zVal < 74 Then zVal = 74
                If zVal > 94 Then zVal = 94
                ActiveWindow.Zoom = zVal
            Else
                ActiveWindow.Zoom = 86
            End If
            With ActiveWindow
                If Not .FreezePanes Then
                    ws.Cells(2, 1).Select
                    .FreezePanes = True
                End If
            End With
        End If
    End If

    gFittedSheetsV18(sk) = 1
    Call EndFastVbaV18(prevCalc)
    If showMsg Then
        MsgBox "Sheet '" & ws.Name & "' laptop screen ke hisab se auto-fit ho gayi hai!", vbInformation, "Fit Screen Ready"
    End If
    On Error GoTo 0
End Sub

Public Sub Ensure_Child_Sheet_Nav_V18(ByVal ws As Worksheet)
    Call Render_Ditto_Child_Nav_V18(ws)
End Sub

Public Sub Render_Standard_ShellV18(ByVal wsIn As Worksheet)
    Call Render_Ditto_Standard_ShellV18(wsIn)
End Sub

Public Sub Render_Sap_Fiori_ShellV18(ByVal wsIn As Worksheet)
    Call Render_Ditto_Sap_ShellV18(wsIn)
End Sub

Public Sub Switch_App_View_ModeV18(ByVal modeName As String)
    Dim wb As Workbook, wsIn As Worksheet, wsAct As Worksheet, shp As Shape, mKey As String, isEx As Boolean, isSap As Boolean
    Dim accent As Long, hdrBg As Long, hdrFg As Long, tblBg As Long, tblFg As Long, cardBd As Long

    Set wb = ThisWorkbook: Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input"): Set wsAct = ActiveSheet
    mKey = UCase(Trim(modeName))
    If mKey <> "EXCEL" And mKey <> "SAP" Then mKey = "STANDARD"
    isEx = (mKey = "EXCEL"): isSap = (mKey = "SAP")
    wsIn.Range("A30").Value = mKey
    wsIn.Range("A30").Font.Color = IIf(isSap, RGB(27, 42, 58), RGB(15, 23, 42))
    Application.ScreenUpdating = False

    wsIn.Columns("A:C").Hidden = isEx
    For Each shp In wsIn.Shapes
        If Left(UCase(shp.Name), 8) = "GD_SIDE_" Then shp.Visible = IIf(isEx, msoFalse, msoTrue)
    Next shp

    If isEx Then
        Render_Excel_RibbonV18 wsIn, "home"
        accent = RGB(33, 115, 70): hdrBg = RGB(33, 115, 70): hdrFg = RGB(255, 255, 255)
        tblBg = RGB(20, 83, 49): tblFg = RGB(255, 255, 255): cardBd = RGB(33, 115, 70)
        wsIn.Range("D5").Value = "QUICK INPUT - TYPED SEQUENCE DEMAND"
        wsIn.Range("R3").Value = "Excel View | F8 Mode | F9 T-Code": wsIn.Range("R3").Font.Color = RGB(33, 115, 70)
        wsIn.Tab.Color = RGB(33, 115, 70)
    ElseIf isSap Then
        Render_Sap_Fiori_ShellV18 wsIn
        accent = RGB(0, 112, 242): hdrBg = RGB(29, 45, 62): hdrFg = RGB(255, 255, 255)
        tblBg = RGB(11, 74, 139): tblFg = RGB(255, 255, 255): cardBd = RGB(0, 112, 242)
        wsIn.Range("D5").Value = "ZQI01 - SAP S/4HANA Dispatch Entry Desk"
        wsIn.Range("R3").Value = "SAP Horizon | F8 Mode | F9 T-Code": wsIn.Range("R3").Font.Color = RGB(0, 87, 194)
        wsIn.Tab.Color = RGB(0, 112, 242)
    Else
        Render_Standard_ShellV18 wsIn
        accent = RGB(99, 102, 241): hdrBg = RGB(255, 255, 255): hdrFg = RGB(15, 23, 42)
        tblBg = RGB(241, 245, 249): tblFg = RGB(30, 41, 59): cardBd = RGB(203, 213, 225)
        wsIn.Range("D5").Value = "Quick Input - Typed Sequence Demand"
        wsIn.Range("R3").Value = "Standard App | F8 Mode | F9 T-Code": wsIn.Range("R3").Font.Color = RGB(37, 99, 235)
        wsIn.Tab.Color = RGB(15, 23, 42)
    End If

    wsIn.Range("D5:J5").Interior.Color = hdrBg: wsIn.Range("D5:J5").Font.Color = hdrFg
    wsIn.Range("L5:R5").Interior.Color = hdrBg: wsIn.Range("L5:R5").Font.Color = hdrFg
    wsIn.Range("L7:R7").Interior.Color = tblBg: wsIn.Range("L7:R7").Font.Color = tblFg
    wsIn.Range("D20:J20").Interior.Color = IIf(isEx, RGB(20, 83, 49), IIf(isSap, RGB(29, 45, 62), RGB(30, 41, 59)))
    With wsIn.Range("D5:J18").Borders(xlEdgeLeft): .LineStyle = xlContinuous: .Weight = IIf(isEx Or isSap, xlMedium, xlThin): .Color = cardBd: End With
    With wsIn.Range("D5:J18").Borders(xlEdgeRight): .LineStyle = xlContinuous: .Weight = IIf(isEx Or isSap, xlMedium, xlThin): .Color = cardBd: End With
    With wsIn.Range("D18:J18").Borders(xlEdgeBottom): .LineStyle = xlContinuous: .Weight = IIf(isEx Or isSap, xlMedium, xlThin): .Color = cardBd: End With
    With wsIn.Range("F13:I14").Borders: .LineStyle = xlContinuous: .Weight = xlMedium: .Color = accent: End With
    wsIn.Range("E13:E14").Interior.Color = IIf(isEx, RGB(234, 244, 238), IIf(isSap, RGB(235, 243, 255), RGB(238, 242, 255)))
    wsIn.Range("E13:E14").Font.Color = IIf(isEx, RGB(20, 83, 49), IIf(isSap, RGB(0, 87, 194), RGB(55, 48, 163)))

    Attach_PreDemand_Matrix_BtnV18 wsIn

    On Error Resume Next
    If UCase(wsAct.Name) = "QUICK_INPUT" Then
        With ActiveWindow
            .FreezePanes = False
            wsIn.Range(IIf(isEx, "D3", "A3")).Select
            .FreezePanes = True
        End With
        wsIn.Range("F13").Select
    Else
        Ensure_Child_Sheet_Nav_V18 wsAct
    End If
    On Error GoTo 0
    ApplyChromeModeV18 (Not isEx)
    FitSheetForCurrentScreenV18 wsAct, False
    Application.ScreenUpdating = True
End Sub

Public Sub GoToQuickInputV18()
    On Error Resume Next
    ThisWorkbook.Worksheets("Quick_Input").Activate
    On Error GoTo 0
End Sub

Public Sub ToggleAppExcelViewV18()
    Dim wsIn As Worksheet, curMode As String
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    curMode = UCase(Trim(CStr(wsIn.Range("A30").Value)))
    If curMode = "EXCEL" Then Switch_App_View_ModeV18 "standard" Else Switch_App_View_ModeV18 "excel"
End Sub

Public Sub Cycle_App_Sap_Excel_ModeV18()
    Dim wsIn As Worksheet, curMode As String
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    curMode = UCase(Trim(CStr(wsIn.Range("A30").Value)))
    If curMode = "STANDARD" Or curMode = "" Then
        Switch_App_View_ModeV18 "sap"
    ElseIf curMode = "SAP" Then
        Switch_App_View_ModeV18 "excel"
    Else
        Switch_App_View_ModeV18 "standard"
    End If
End Sub

Public Sub Open_SAP_TCode_Search_V18()
    Dim wb As Workbook, rawCode As String, canTcd As Boolean, code As String, tgtSheet As String, tgtMacro As String, newMode As String
    Set wb = ThisWorkbook
    rawCode = SafeInputBoxV18( _
        "SAP T-Code / App Command Search (Shortcut: F9):" & vbCrLf & vbCrLf & _
        "SHEETS:  ZQI01 (Quick) | VL01N (Demand) | ZRP02 (Route) | MB52 (FG) | VL10B (OBD Punch) | VL06O (Reco) | VA05N (Pending) | VA05 (Row-Wise) | VF05 (Archive) | VF04 (Freight) | MC.9 (MIS) | XD03 (Master) | ZLDF (Loading Floor) | ZBAY (Bay Seq) | ZOPR (Ops Radar) | ZSLF (Self-Builder)" & vbCrLf & _
        "MACROS:  VA01 (Import) | ZGEN (Run Demand) | ZF4 (Popup) | ZSCH (Search) | Z1L (1-Line) | ZWHA (WhatsApp) | ZBLK (Bulk Pad) | ZSKP (Skipped) | ZAUD (Audit) | ZEOD (EOD Wizard) | ZCHL (Challan Print) | ZEXP (Apply & Sync)", _
        "SAP T-Code Command Box [F9]", "VL01N", canTcd)
    If canTcd Then Exit Sub
    code = UCase(Trim(rawCode))
    If Left(code, 2) = "/N" Or Left(code, 2) = "/O" Then code = Mid(code, 3)
    code = Trim(code)
    If code = "" Then Exit Sub

    Select Case code
        Case "ZQI01", "QUICK", "HOME": tgtSheet = "Quick_Input"
        Case "VL01N", "DEMAND", "ZDV": tgtSheet = "Demand_View"
        Case "ZRP02", "ROUTE": tgtSheet = "Route_Summary,Pending_Route_Summary"
        Case "MB52", "FG", "STOCK": tgtSheet = "FG_Stock_Master"
        Case "VL10B", "OBD", "PUNCH": tgtSheet = "OBD_Punch_Sheet"
        Case "VL06O", "RECO": tgtSheet = "Truck_Date_Reco,360_Full_Reconciliation,Line_By_Line_Audit"
        Case "VA05N", "PENDING", "CLEANED": tgtSheet = "Cleaned_Data"
        Case "VA05", "ROW", "ROWWISE": tgtSheet = "Demand_Row_Wise"
        Case "VF05", "ARCHIVE": tgtSheet = "Demand_Archive"
        Case "VF04", "FREIGHT": tgtSheet = "Freight_Settlement_Ledger"
        Case "MC.9", "MC9", "MIS": tgtSheet = "MIS_Executive_Summary"
        Case "ZMRG", "MERGED": tgtSheet = "All_Demands_Merged"
        Case "ZIND", "INDIV": tgtSheet = "All_Demands_Individual"
        Case "XD03", "MASTER": tgtSheet = "Master_Sheet,Vehicle_Master,DR_Agency_Route_Master"
        Case "ZLDF", "FLOOR", "LOADING": tgtSheet = "Loading_Floor_Guard"
        Case "ZBAY", "BAY", "SEQ": tgtSheet = "Loading_Sequence"
        Case "ZOPR", "RADAR", "OPS": tgtSheet = "Ops_Radar_Reports"
        Case "ZSLF", "STUDIO", "BUILDER": tgtSheet = "Self_Builder_Studio"
        Case "ZTLY", "TALLY": tgtSheet = "Product_Tally"
        Case "ZREG", "REGISTER": tgtSheet = "Dispatch_Reg_Summary,Dispatch_Reg_Details"
        Case "VA01", "IMP", "IMPORT": tgtMacro = "Import_Pending_Order_File"
        Case "ZGEN", "RUN", "GEN": tgtMacro = "Run_Demand_In_Typed_Sequence"
        Case "ZF4", "POPUP": tgtMacro = "Open_Quick_Popup_Window_V18"
        Case "ZSCH", "FINDALL": tgtMacro = "Quick_Search_Anywhere_V18"
        Case "Z1L", "EXPRESS", "1LINE": tgtMacro = "Express_One_Line_Entry_V18"
        Case "ZWHA", "WHATSAPP": tgtMacro = "Paste_WhatsApp_To_QuickInput_V18"
        Case "ZBLK", "BULK": tgtMacro = "Bulk_Multi_Truck_Batch_V18"
        Case "ZSKP", "SKIPPED": tgtMacro = "Find_Skipped_Open_Orders_V18"
        Case "ZSHO", "SHORT": tgtMacro = "Check_Agency_Wise_Short_Variants_V18"
        Case "ZCLN", "CLONE": tgtMacro = "Clone_Active_Demand_To_New_Truck_V18"
        Case "ZFND", "FIND": tgtMacro = "Smart_Party_Finder_And_Append_V18"
        Case "ZEXP", "SYNC", "APPLY": tgtMacro = "Apply_All_Logic_And_Sync_Everything"
        Case "ZFIT", "FIT", "FLEX": tgtMacro = "Quick_Grid_AutoFit_And_Flex"
        Case "ZBAK", "BAK", "BACKUP": tgtMacro = "Peek_Date_Backup_Workspace_V18"
        Case "ZAUD", "AUDIT": tgtMacro = "Run_Daily_Audit_Health_Check_V18"
        Case "ZEOD", "EOD": tgtMacro = "Run_EOD_Closing_Wizard_V18"
        Case "ZCHL", "CHALLAN", "R55": tgtMacro = "Print_Delivery_Challan_V18"
        Case "ZA5C", "A5", "GATEPASS": tgtMacro = "Print_A5_Gate_Challan_V18"
        Case "ZPRT", "PRINT", "A4": tgtMacro = "Print_Demand_A4_Menu_V18"
        Case "ZSLP", "SLIPS": tgtMacro = "Print_Party_Delivery_Slips_V18"
        Case "ZSEQ", "LIFO": tgtMacro = "Build_Loading_Sequence_Manifest_V18"
        Case "ZPDF", "PDF": tgtMacro = "Export_Active_Sheet_PDF_V18"
        Case "ZDAY", "DAY": tgtMacro = "Daily_Summary_And_Clear"
        Case "SAVE", "ZSAV": tgtMacro = "Save_Current_Demand_Record"
        Case "SAP", "FIORI": newMode = "sap"
        Case "STD", "STANDARD", "APP": newMode = "standard"
        Case "EXCEL", "XL": newMode = "excel"
        Case Else
            MsgBox "T-Code '" & code & "' nahi mila. ZQI01, VL01N, VL06O, ZLDF, ZBAY/ZSEQ, ZOPR, ZCHL, ZA5C, ZPRT, ZSLP, ZEOD try karein.", vbExclamation, "SAP T-Code Not Found"
            Exit Sub
    End Select

    If newMode <> "" Then
        Switch_App_View_ModeV18 newMode
    ElseIf tgtMacro <> "" Then
        Application.Run tgtMacro
    ElseIf tgtSheet <> "" Then
        Resolve_Or_Build_Sheet_V18 tgtSheet
    End If
End Sub

Public Sub OnRibbonButtonClickV18()
    Call Handle_Ditto_Ribbon_Click_V18
End Sub

Public Sub DetectDemandViewColsV18(ByVal wsView As Worksheet, ByRef colRt As Long, ByRef colAG As Long, ByRef colDR As Long, ByRef colSO As Long, ByRef colPty As Long, ByRef pStart As Long, ByRef colTot As Long)
    Dim lastC As Long, c As Long, h As String
    colRt = 3: colAG = 4: colDR = 5: colSO = 6: colPty = 7: pStart = 8
    lastC = wsView.Cells(4, wsView.Columns.Count).End(xlToLeft).Column
    If lastC < 8 Then lastC = 14
    For c = 1 To Application.Min(lastC, 25)
        h = UCase(Trim(CStr(wsView.Cells(4, c).Value)))
        If InStr(h, "ROUTE") > 0 Then colRt = c
        If InStr(h, "AG ") > 0 Or h = "AG" Then colAG = c
        If InStr(h, "DR ") > 0 Or h = "DR" Then colDR = c
        If InStr(h, "SALES ORDER") > 0 Then colSO = c
        If InStr(h, "PLANT") > 0 Or InStr(h, "DIST") > 0 Or InStr(h, "SO DATE") > 0 Then pStart = 11
        If InStr(h, "PARTY") > 0 Or InStr(h, "FARMER") > 0 Then colPty = c: If c >= 10 Then pStart = 11
        If h = "TOTAL" Then colTot = c: Exit For
    Next c
    If colTot < pStart Then colTot = FindTotalColV16(wsView)
    If colPty = 7 And pStart >= 11 Then colPty = 10
End Sub

Public Sub GetLogisticsInfoForTruckV18(ByVal wb As Workbook, ByVal wsView As Worksheet, ByVal vehNo As String, ByRef dId As String, ByRef obdNo As String, ByRef transp As String, ByRef drv As String, ByRef mob As String, ByRef capBags As Long)
    Dim gpTxt As String, parts() As String, i As Long, tok As String, r As Long, lastR As Long, wsV As Worksheet, wsArch As Worksheet
    transp = "-": drv = "-": mob = "-": capBags = 360: obdNo = "PENDING PUNCH"
    gpTxt = Trim(CStr(wsView.Cells(2, 9).Value))
    If gpTxt <> "" Then
        parts = Split(gpTxt, "|")
        For i = 0 To UBound(parts)
            tok = Trim(parts(i))
            If InStr(1, UCase(tok), "DRIVER:") > 0 Then drv = Trim(Mid(tok, InStr(tok, ":") + 1))
            If InStr(1, UCase(tok), "MOB:") > 0 Then mob = Trim(Mid(tok, InStr(tok, ":") + 1))
            If InStr(1, UCase(tok), "TRANSPORTER:") > 0 Then transp = Trim(Mid(tok, InStr(tok, ":") + 1))
        Next i
    End If
    If SheetExistsV16(wb, "Vehicle_Master") Then
        Set wsV = wb.Worksheets("Vehicle_Master"): lastR = wsV.Cells(wsV.Rows.Count, 2).End(xlUp).Row
        For r = 3 To lastR
            If UCase(Trim(CStr(wsV.Cells(r, 2).Value))) = UCase(Trim(vehNo)) Then
                If transp = "-" And Trim(CStr(wsV.Cells(r, 3).Value)) <> "" Then transp = Trim(CStr(wsV.Cells(r, 3).Value))
                If drv = "-" And Trim(CStr(wsV.Cells(r, 4).Value)) <> "" Then drv = Trim(CStr(wsV.Cells(r, 4).Value))
                If mob = "-" And Trim(CStr(wsV.Cells(r, 5).Value)) <> "" Then mob = Trim(CStr(wsV.Cells(r, 5).Value))
                If Val(wsV.Cells(r, 7).Value) > 0 Then capBags = CLng(Val(wsV.Cells(r, 7).Value))
                Exit For
            End If
        Next r
    End If
    If SheetExistsV16(wb, "Demand_Archive") Then
        Set wsArch = wb.Worksheets("Demand_Archive"): lastR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastR
            If Trim(CStr(wsArch.Cells(r, 1).Value)) = dId And Trim(CStr(wsArch.Cells(r, 13).Value)) <> "" Then
                obdNo = Trim(CStr(wsArch.Cells(r, 13).Value)): Exit For
            End If
        Next r
    End If
End Sub

Public Sub Switch_Loading_Seq_Truck_V18()
    Call Preview_Saved_Demand
    Call Build_Loading_Sequence_Manifest_V18
End Sub

Public Sub Configure_Loading_Seq_V18()
    Dim wsSeq As Worksheet, bStr As String, cStr As String, canF As Boolean
    Set wsSeq = GetOrCreateSheetV16(ThisWorkbook, "Loading_Sequence")
    bStr = Trim(SafeInputBoxV18("Truck me kitne Bays / Loading Lines chahiye? (e.g. 4, 6, 8, 10):", "Loading Bays Count", IIf(Val(wsSeq.Range("Z1").Value) > 0, CStr(wsSeq.Range("Z1").Value), "6"), canF))
    If canF Or bStr = "" Then Exit Sub
    cStr = Trim(SafeInputBoxV18("Truck ki Total Bag Capacity kitni hai? (e.g. 360 for 18MT, 500 for 25MT):", "Truck Capacity (Bags)", IIf(Val(wsSeq.Range("AA1").Value) > 0, CStr(wsSeq.Range("AA1").Value), "360"), canF))
    If canF Or cStr = "" Then Exit Sub
    wsSeq.Range("Z1").Value = Application.Max(1, Application.Min(20, CLng(Val(bStr))))
    wsSeq.Range("AA1").Value = Application.Max(1, CLng(Val(cStr)))
    Call Build_Loading_Sequence_Manifest_V18
End Sub

Public Sub Toggle_Loading_Seq_Zone_V18()
    Dim wsSeq As Worksheet, cur As String
    Set wsSeq = GetOrCreateSheetV16(ThisWorkbook, "Loading_Sequence")
    cur = UCase(Trim(CStr(wsSeq.Range("AB1").Value)))
    wsSeq.Range("AB1").Value = IIf(cur = "FIFO", "LIFO", "FIFO")
    Call Build_Loading_Sequence_Manifest_V18
End Sub

Public Sub Toggle_Loading_Seq_BW_V18()
    Dim wsSeq As Worksheet, isBw As Boolean
    Set wsSeq = GetOrCreateSheetV16(ThisWorkbook, "Loading_Sequence")
    isBw = (UCase(Trim(CStr(wsSeq.Range("AC1").Value))) = "BW")
    wsSeq.Range("AC1").Value = IIf(isBw, "COLOR", "BW")
    Call Build_Loading_Sequence_Manifest_V18
End Sub

Public Sub Build_Loading_Sequence_Manifest_V18()
    Dim wb As Workbook, wsView As Worksheet, wsSeq As Worksheet, prevCalc As Long
    Dim dId As String, veh As String, clr As String, obdNo As String, transp As String, drv As String, mob As String, capB As Long
    Dim colRt As Long, colAG As Long, colDR As Long, colSO As Long, colPty As Long, pStart As Long, totCol As Long
    Dim lastR As Long, r As Long, pCol As Long, skuCnt As Long, partyCnt As Long, i As Long, j As Long, outR As Long
    Dim numBays As Long, capBags As Long, isFifo As Boolean, bwMode As Boolean, firm As String
    Dim pIdx() As Long, pZone() As String, pBays() As String, pTot() As Double, grandBags As Double
    Dim totCols As Long, sumStartR As Long, bayStartR As Long, bayEndR As Long, bIdx As Long, endColLet As String
    Dim remPartyBags As Double, allocBags As Double, bayCapEach As Double, curB As Long, bayRem As Double
    Dim bayPartyTxt() As String, bayZoneTxt() As String, baySkuQty() As Double, sCol As Long, tmpIdx As Long

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Then MsgBox "Pehle kisi Demand ko Demand_View me load karein.", vbExclamation: Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    veh = Trim(CStr(wsView.Cells(1, 2).Value)): clr = Trim(CStr(wsView.Cells(2, 2).Value)): dId = Trim(CStr(wsView.Cells(2, 7).Value))
    If dId = "" Then
        MsgBox "Demand_View me koi Truck load nahi hai -- pehle Preview Saved Demand se Truck select karein.", vbInformation, "Loading Sequence"
        Exit Sub
    End If

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrSeq
    Set wsSeq = GetOrCreateSheetV16(wb, "Loading_Sequence")
    numBays = CLng(Val(wsSeq.Range("Z1").Value)): If numBays < 1 Or numBays > 20 Then numBays = 6
    capBags = CLng(Val(wsSeq.Range("AA1").Value))
    isFifo = (UCase(Trim(CStr(wsSeq.Range("AB1").Value))) = "FIFO")
    bwMode = (UCase(Trim(CStr(wsSeq.Range("AC1").Value))) = "BW")

    Call DetectDemandViewColsV18(wsView, colRt, colAG, colDR, colSO, colPty, pStart, totCol)
    Call GetLogisticsInfoForTruckV18(wb, wsView, veh, dId, obdNo, transp, drv, mob, capB)
    If capBags <= 0 Then capBags = IIf(capB > 0, capB, 360)
    firm = Trim(CStr(GetOrCreateSheetV16(wb, "Quick_Input").Range("A34").Value)): If firm = "" Then firm = "PNPL"

    lastR = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row
    Dim activeSkuCols() As Long, kSku As Long
    ReDim activeSkuCols(1 To Application.Max(1, totCol - pStart))
    skuCnt = 0
    For pCol = pStart To totCol - 1
        If Application.Sum(wsView.Range(wsView.Cells(5, pCol), wsView.Cells(lastR - 1, pCol))) > 0 Then
            skuCnt = skuCnt + 1: activeSkuCols(skuCnt) = pCol
        End If
    Next pCol
    If skuCnt = 0 Then skuCnt = 1: activeSkuCols(1) = pStart

    ReDim pIdx(1 To Application.Max(1, lastR)): ReDim pZone(1 To Application.Max(1, lastR))
    ReDim pBays(1 To Application.Max(1, lastR)): ReDim pTot(1 To Application.Max(1, lastR))
    partyCnt = 0: grandBags = 0
    For r = 5 To lastR - 1
        If Trim(CStr(wsView.Cells(r, colDR).Value)) <> "" And Val(wsView.Cells(r, totCol).Value) > 0 Then
            partyCnt = partyCnt + 1
            pIdx(partyCnt) = r: pTot(partyCnt) = Val(wsView.Cells(r, totCol).Value)
            grandBags = grandBags + pTot(partyCnt)
        End If
    Next r
    If partyCnt = 0 Then Call EndFastVbaV18(prevCalc): MsgBox "Demand_View me 0 bags hain.", vbExclamation: Exit Sub
    If grandBags > capBags Then capBags = CLng(grandBags)

    For i = 1 To partyCnt
        If Not isFifo Then
            tmpIdx = partyCnt - i + 1
        Else
            tmpIdx = i
        End If
        If tmpIdx <> i And i < tmpIdx And Not isFifo Then
            r = pIdx(i): pIdx(i) = pIdx(tmpIdx): pIdx(tmpIdx) = r
            Dim tv As Double: tv = pTot(i): pTot(i) = pTot(tmpIdx): pTot(tmpIdx) = tv
        End If
    Next i

    wsSeq.Cells.Clear
    wsSeq.Range("Z1").Value = numBays: wsSeq.Range("AA1").Value = capBags
    wsSeq.Range("AB1").Value = IIf(isFifo, "FIFO", "LIFO"): wsSeq.Range("AC1").Value = IIf(bwMode, "BW", "COLOR")
    wsSeq.Range("Z1:AC1").Font.Color = RGB(255, 255, 255)

    totCols = Application.Max(7, 3 + skuCnt + 3)
    endColLet = Split(wsSeq.Cells(1, totCols).Address(True, False), "$")(0)

    wsSeq.Range("A3:" & Split(wsSeq.Cells(1, totCols - 2).Address(True, False), "$")(0) & "3").Merge
    wsSeq.Cells(3, 1).Value = "TRUCK LOADING MANIFEST & BAY SEQUENCE"
    wsSeq.Range(wsSeq.Cells(3, totCols - 1), wsSeq.Cells(3, totCols)).Merge
    wsSeq.Cells(3, totCols - 1).Value = "SLIP: " & dId
    With wsSeq.Range("A3:" & endColLet & "3")
        .Interior.Color = IIf(bwMode, RGB(255, 255, 255), RGB(15, 23, 42))
        .Font.Color = IIf(bwMode, RGB(0, 0, 0), RGB(255, 255, 255))
        .Font.Bold = True: .Font.Size = 13: .Borders.LineStyle = xlContinuous
    End With
    wsSeq.Range("A4:" & endColLet & "4").Merge
    wsSeq.Cells(4, 1).Value = IIf(isFifo, "FIFO SEQUENCE", "LIFO LOADING SEQUENCE & WAREHOUSE STAGING SLIP (CABIN LOAD 1ST -> GATE UNLOAD 1ST)") & "  |  Date: " & Format(Now, "dd.mm.yyyy") & "  |  Firm: " & firm
    With wsSeq.Range("A4:" & endColLet & "4"): .Interior.Color = IIf(bwMode, RGB(255, 255, 255), RGB(241, 245, 249)): .Font.Bold = True: .Font.Size = 9.5: .Borders.LineStyle = xlContinuous: End With

    wsSeq.Range("A6:" & endColLet & "6").Value = Array("Vehicle Reg No", "Driver & Mobile", "Planned / Capacity", "Loading Structure", "SAP OBD / Colour", "Transporter", "Mode")
    wsSeq.Range("A7:" & endColLet & "7").Value = Array(veh, drv & " (" & mob & ")", grandBags & " / " & capBags & " Bags (" & Format(grandBags * 50 / 1000, "0.00") & " MT)", numBays & " Bays (" & IIf(isFifo, "FIFO", "LIFO") & ")", obdNo & " [" & clr & "]", transp, IIf(bwMode, "B&W Print", "Color Web"))
    With wsSeq.Range("A6:" & endColLet & "6"): .Interior.Color = IIf(bwMode, RGB(241, 245, 249), RGB(226, 232, 240)): .Font.Bold = True: .Font.Size = 9: .Borders.LineStyle = xlContinuous: End With
    With wsSeq.Range("A7:" & endColLet & "7"): .Font.Bold = True: .Font.Size = 10: .Borders.LineStyle = xlContinuous: End With

    wsSeq.Range("A9:G9").Merge: wsSeq.Cells(9, 1).Value = "SECTION 1: PARTY ZONE & BAY MAPPING SUMMARY"
    With wsSeq.Range("A9:G9"): .Interior.Color = IIf(bwMode, RGB(255, 255, 255), RGB(30, 58, 138)): .Font.Color = IIf(bwMode, RGB(0, 0, 0), RGB(255, 255, 255)): .Font.Bold = True: .Borders.LineStyle = xlContinuous: End With
    wsSeq.Range("A10:G10").Value = Array("Load Order", "Party / Customer Details", "DR / AG Code", "Target Zone", "Assigned Bays", "Total Bags", "Weight (MT)")
    With wsSeq.Range("A10:G10"): .Interior.Color = IIf(bwMode, RGB(241, 245, 249), RGB(30, 41, 59)): .Font.Color = IIf(bwMode, RGB(0, 0, 0), RGB(255, 255, 255)): .Font.Bold = True: .Borders.LineStyle = xlContinuous: End With

    ReDim bayPartyTxt(1 To numBays): ReDim bayZoneTxt(1 To numBays): ReDim baySkuQty(1 To numBays, 1 To skuCnt)
    bayCapEach = Application.Max(1, grandBags / numBays)
    curB = 1: bayRem = bayCapEach
    For i = 1 To numBays
        bayZoneTxt(i) = IIf(i <= Application.Max(1, Int(numBays / 3)), "CABIN SIDE (Load 1st)", IIf(i > numBays - Application.Max(1, Int(numBays / 3)), "GATE SIDE (Unload 1st)", "MIDDLE SECTION"))
    Next i

    For i = 1 To partyCnt
        r = pIdx(i)
        pZone(i) = IIf(i = 1 And partyCnt > 1, "Cabin Side (Last Unload)", IIf(i = partyCnt, "Gate Side (1st Unload)", "Middle Section"))
        Dim firstB As Long, lastB As Long: firstB = curB: lastB = curB
        remPartyBags = pTot(i)
        Do While remPartyBags > 0.001 And curB <= numBays
            allocBags = Application.Min(remPartyBags, IIf(curB = numBays, remPartyBags + 1, bayRem))
            If allocBags <= 0 Then curB = curB + 1: bayRem = bayCapEach: If curB > numBays Then Exit Do
            allocBags = Application.Min(remPartyBags, IIf(curB = numBays, remPartyBags, bayRem))
            lastB = curB
            bayPartyTxt(curB) = Trim(bayPartyTxt(curB) & IIf(bayPartyTxt(curB) <> "", " + ", "") & Left(CStr(wsView.Cells(r, colPty).Value), 22) & " (" & allocBags & ")")
            For kSku = 1 To skuCnt
                Dim ratio As Double: ratio = allocBags / Application.Max(1, pTot(i))
                baySkuQty(curB, kSku) = baySkuQty(curB, kSku) + Round(Val(wsView.Cells(r, activeSkuCols(kSku)).Value) * ratio, 0)
            Next kSku
            remPartyBags = remPartyBags - allocBags
            bayRem = bayRem - allocBags
            If bayRem <= 0.5 And curB < numBays Then curB = curB + 1: bayRem = bayCapEach
        Loop
        pBays(i) = IIf(firstB = lastB, "Line " & firstB, "Line " & firstB & "-" & lastB)
    Next i

    sumStartR = 11: outR = 10
    For i = 1 To partyCnt
        outR = outR + 1: r = pIdx(i)
        wsSeq.Range("A" & outR & ":G" & outR).Value = Array("#" & i & " (" & IIf(i = 1, "1st Load", IIf(i = partyCnt, "Last Load", "Mid")) & ")", wsView.Cells(r, colPty).Value, wsView.Cells(r, colDR).Value & " / " & wsView.Cells(r, colAG).Value, pZone(i), pBays(i), pTot(i), Round(pTot(i) * 50 / 1000, 2))
        wsSeq.Cells(outR, 7).NumberFormat = "0.00": wsSeq.Range("A" & outR & ":G" & outR).Borders.LineStyle = xlContinuous
        If Not bwMode Then wsSeq.Range("D" & outR).Interior.Color = IIf(i = 1, RGB(224, 231, 255), IIf(i = partyCnt, RGB(254, 243, 199), RGB(240, 253, 250)))
    Next i

    outR = outR + 2
    wsSeq.Range("A" & outR & ":" & endColLet & outR).Merge
    wsSeq.Cells(outR, 1).Value = "SECTION 2: VISUAL TRUCK BAY-BY-BAY MATRIX  [<<< CABIN (LOAD 1st)  --->  GATE (UNLOAD 1st) >>>]"
    With wsSeq.Range("A" & outR & ":" & endColLet & outR): .Interior.Color = IIf(bwMode, RGB(255, 255, 255), RGB(15, 23, 42)): .Font.Color = IIf(bwMode, RGB(0, 0, 0), RGB(255, 255, 255)): .Font.Bold = True: .Borders.LineStyle = xlContinuous: End With

    outR = outR + 1
    wsSeq.Cells(outR, 1).Value = "Loading Bay": wsSeq.Cells(outR, 2).Value = "Zone Position": wsSeq.Cells(outR, 3).Value = "Party Loaded"
    For kSku = 1 To skuCnt
        wsSeq.Cells(outR, 3 + kSku).Value = Left(CStr(wsView.Cells(4, activeSkuCols(kSku)).Value), 16)
    Next kSku
    wsSeq.Cells(outR, 3 + skuCnt + 1).Value = "Bay Bags": wsSeq.Cells(outR, 3 + skuCnt + 2).Value = "Target Cap": wsSeq.Cells(outR, 3 + skuCnt + 3).Value = "Flow Arrow"
    With wsSeq.Range(wsSeq.Cells(outR, 1), wsSeq.Cells(outR, totCols)): .Interior.Color = IIf(bwMode, RGB(226, 232, 240), RGB(30, 41, 59)): .Font.Color = IIf(bwMode, RGB(0, 0, 0), RGB(255, 255, 255)): .Font.Bold = True: .WrapText = True: .Borders.LineStyle = xlContinuous: End With

    bayStartR = outR + 1
    Dim firstSkuLet As String, lastSkuLet As String
    firstSkuLet = Split(wsSeq.Cells(1, 4).Address(True, False), "$")(0)
    lastSkuLet = Split(wsSeq.Cells(1, 3 + skuCnt).Address(True, False), "$")(0)
    For bIdx = 1 To numBays
        outR = outR + 1
        wsSeq.Cells(outR, 1).Value = "Line " & bIdx: wsSeq.Cells(outR, 2).Value = bayZoneTxt(bIdx): wsSeq.Cells(outR, 3).Value = IIf(bayPartyTxt(bIdx) = "", "(Reserve / Empty)", bayPartyTxt(bIdx))
        For kSku = 1 To skuCnt
            wsSeq.Cells(outR, 3 + kSku).Value = baySkuQty(bIdx, kSku)
        Next kSku
        wsSeq.Cells(outR, 3 + skuCnt + 1).Formula = "=SUM(" & firstSkuLet & outR & ":" & lastSkuLet & outR & ")"
        wsSeq.Cells(outR, 3 + skuCnt + 2).Value = Round(capBags / numBays, 0)
        wsSeq.Cells(outR, 3 + skuCnt + 3).Value = IIf(bIdx = 1, ">>> CABIN START >>>", IIf(bIdx = numBays, ">>> GATE DOOR EXIT", "   |  NEXT BAY  v"))
        wsSeq.Range(wsSeq.Cells(outR, 1), wsSeq.Cells(outR, totCols)).Borders.LineStyle = xlContinuous
        If Not bwMode Then wsSeq.Cells(outR, 2).Interior.Color = IIf(InStr(bayZoneTxt(bIdx), "CABIN") > 0, RGB(224, 231, 255), IIf(InStr(bayZoneTxt(bIdx), "GATE") > 0, RGB(254, 243, 199), RGB(236, 253, 245)))
    Next bIdx
    bayEndR = outR

    outR = outR + 1
    wsSeq.Cells(outR, 1).Value = "GRAND TOTAL": wsSeq.Cells(outR, 3).Value = partyCnt & " Parties | " & numBays & " Bays"
    For kSku = 1 To skuCnt + 1
        sCol = 3 + kSku: Dim sLet As String: sLet = Split(wsSeq.Cells(1, sCol).Address(True, False), "$")(0)
        wsSeq.Cells(outR, sCol).Formula = "=SUM(" & sLet & bayStartR & ":" & sLet & bayEndR & ")"
    Next kSku
    wsSeq.Cells(outR, 3 + skuCnt + 2).Value = capBags
    With wsSeq.Range(wsSeq.Cells(outR, 1), wsSeq.Cells(outR, totCols)): .Font.Bold = True: .Interior.Color = RGB(226, 232, 240): .Borders.LineStyle = xlContinuous: End With

    outR = outR + 3
    wsSeq.Cells(outR, 1).Value = "Prepared By (Dispatch)": wsSeq.Cells(outR, 3).Value = "Godown Supervisor (Bay Verified)": wsSeq.Cells(outR, totCols - 1).Value = "Driver / Gate Check"
    wsSeq.Range(wsSeq.Cells(outR, 1), wsSeq.Cells(outR, totCols)).Font.Bold = True

    Call FastSheetLayoutAndPrintV18(wsSeq, "Loading_Sequence", 0, 20)
    With wsSeq.PageSetup
        .Orientation = xlLandscape: .PaperSize = xlPaperA4: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .PrintArea = "$A$3:" & endColLet & outR
    End With
    wsSeq.Rows(1).RowHeight = 64
    wsSeq.Activate
    Call EndFastVbaV18(prevCalc)
    Call Render_Print_Toolbar_Row2_V18(wsSeq, "Select Truck|MACRO:Switch_Loading_Seq_Truck_V18|BL;Set Bays & Cap|MACRO:Configure_Loading_Seq_V18|I;Flip LIFO/FIFO|MACRO:Toggle_Loading_Seq_Zone_V18|A;Color/B&W Toggle|MACRO:Toggle_Loading_Seq_BW_V18|S;Print Manifest|MACRO:Preview_Active_Print_Sheet_V18|B;Export Landscape PDF|MACRO:Export_Active_Sheet_PDF_V18|G;A5 Challan|MACRO:Print_A5_Gate_Challan_V18|W;Rule 55 Challan|MACRO:Print_Delivery_Challan_V18|W")
    Call SyncActiveSheetAppShellV18(True)
    Exit Sub
ErrSeq:
    Call EndFastVbaV18(prevCalc): MsgBox "Loading Sequence error: " & Err.Description, vbExclamation
End Sub
`;

const V18_DITTO_SHELL_MOD7 = `
'====================================================================
' GAADIDISPATCH V18 - MODULE 7: 100% DITTO SIDEBAR, TABS, DATE BAR & CHILD NAV
'====================================================================

Public Function Resolve_Or_Build_Sheet_V18(ByVal sheetCsv As String) As Boolean
    Dim wb As Workbook, pts() As String, i As Long, cand As String, primaryName As String
    Set wb = ThisWorkbook
    pts = Split(Trim(sheetCsv), ",")
    If UBound(pts) < 0 Then Exit Function
    primaryName = Trim(pts(0))

    For i = LBound(pts) To UBound(pts)
        cand = Trim(pts(i))
        If cand <> "" Then
            If SheetExistsV16(wb, cand) Then
                wb.Worksheets(cand).Activate
                Resolve_Or_Build_Sheet_V18 = True
                Exit Function
            End If
        End If
    Next i

    Select Case UCase(primaryName)
        Case "ROUTE_SUMMARY", "PENDING_ROUTE_SUMMARY"
            Call Build_Route_Wise_FG_Plans
        Case "DEMAND_ROW_WISE"
            Call Build_Row_Wise_Demand_Sheet
        Case "ALL_DEMANDS_MERGED", "ALL_DEMANDS_INDIVIDUAL"
            If SheetExistsV16(wb, "Demand_Archive") Then
                Call RefreshMergedAndIndividualSheetsV16(wb, wb.Worksheets("Demand_Archive"))
            End If
        Case "OBD_PUNCH_SHEET"
            Call Export_SAP_Punch_List
        Case "FREIGHT_SETTLEMENT_LEDGER", "MIS_EXECUTIVE_SUMMARY"
            Call Build_Freight_And_MIS_Report
        Case "ORDER_PRODUCTION_PLAN", "PENDING_PLANT_SUMMARY"
            Call Build_Pending_Summary_And_Prod_Plan
        Case "REMAINING_OPEN_BALANCE"
            Call Check_Remaining_Open_Balance
        Case "DAILY_VEHICLE_SUMMARY"
            Call Daily_Summary_And_Clear
        Case "OPS_RADAR_REPORTS", "LOADING_FLOOR_GUARD", "LOADING_SEQUENCE", "MASTER_SHEET", "SELF_BUILDER_STUDIO"
            Call Build_Operational_Ditto_Sheets_V18(primaryName)
    End Select

    For i = LBound(pts) To UBound(pts)
        cand = Trim(pts(i))
        If cand <> "" And SheetExistsV16(wb, cand) Then
            wb.Worksheets(cand).Activate
            Resolve_Or_Build_Sheet_V18 = True
            Exit Function
        End If
    Next i
    MsgBox "Sheet '" & primaryName & "' abhi generate nahi hui hai. Pehle Data import ya Apply All & Sync chalayein.", vbInformation, "Sheet Navigation"
End Function

Public Function IsSheetHighlightedForDeskV18(ByVal deskMode As String, ByVal sheetCode As String) As Boolean
    Dim d As String, s As String
    d = UCase(Trim(deskMode)): s = UCase(Trim(sheetCode))
    If d = "BILLING" Or d = "" Then
        IsSheetHighlightedForDeskV18 = True
        Exit Function
    End If
    If d = "GODOWN" Then
        IsSheetHighlightedForDeskV18 = (InStr(1, "|LOADING_FLOOR_GUARD|LOADING_SEQUENCE|FG_STOCK_MASTER|DEMAND_VIEW|OPS_RADAR_REPORTS|ALL_DEMANDS_INDIVIDUAL|PRODUCT_TALLY|PARTIAL_REDUCED_MATERIALS|QUICK_INPUT|DEMAND_ARCHIVE|", "|" & s & "|") > 0)
        Exit Function
    End If
    If d = "GATE" Then
        IsSheetHighlightedForDeskV18 = (InStr(1, "|LOADING_FLOOR_GUARD|LOADING_SEQUENCE|DEMAND_VIEW|OPS_RADAR_REPORTS|ALL_DEMANDS_INDIVIDUAL|FREIGHT_SETTLEMENT_LEDGER|MASTER_SHEET|DAILY_VEHICLE_SUMMARY|DEMAND_ARCHIVE|", "|" & s & "|") > 0)
        Exit Function
    End If
    IsSheetHighlightedForDeskV18 = True
End Function

Public Sub Render_Ditto_SidebarV18(ByVal wsIn As Worksheet, ByVal isSap As Boolean)
    Dim i As Long, sLeft As Double, sW As Double, yCur As Double, bW3 As Double
    Dim deskMode As String, firmTitle As String, roleKey As String, roleLbl As String
    Dim bgSide As Long, sheetSpecs() As String, utilSpecs() As String, pts() As String
    Dim bgH As String, bdH As String, fgH As String, isFocus As Boolean

    bgSide = IIf(isSap, RGB(27, 42, 58), RGB(15, 23, 42))
    wsIn.Range("A1:B120").Interior.Color = bgSide
    sLeft = wsIn.Range("A1").Left + 4
    sW = wsIn.Range("A1:B1").Width - 8
    deskMode = UCase(Trim(CStr(wsIn.Range("A32").Value))): If deskMode = "" Then deskMode = "BILLING"
    firmTitle = Trim(CStr(wsIn.Range("A34").Value)): If firmTitle = "" Then firmTitle = "PNPL"
    roleKey = UCase(Trim(CStr(wsIn.Range("A40").Value))): If roleKey = "" Then roleKey = "FULL_ADMIN"
    roleLbl = IIf(roleKey = "DISPATCH_PLANNER", "Planner", IIf(roleKey = "SAP_OPERATOR", "SAP Ops", IIf(roleKey = "LOADING_SUPERVISOR", "Supervisor", IIf(roleKey = "ACCOUNTS_FREIGHT", "Accounts", "Full Admin"))))

    ' 1. Brand Header + F4 Popup + Desk Mode Switcher + Staff Role Preset
    yCur = 3
    MakeBtnV18 wsIn, "GD_SIDE_BRAND", firmTitle & "  |  " & IIf(isSap, "SAP FIORI", "DISPATCH OS"), sLeft, yCur, sW, 20, _
        HexToRgbV18(IIf(isSap, "0070F2", "0F172A")), HexToRgbV18(IIf(isSap, "0057C2", "334155")), HexToRgbV18("FFFFFF"), _
        "OnRibbonButtonClickV18", IIf(isSap, "MACRO:Open_SAP_TCode_Search_V18", "VIEW:sap"), 0.14, True, 8.5
    yCur = yCur + 22

    MakeBtnV18 wsIn, "GD_SIDE_POPUP", "Quick Input Popup [F4]", sLeft, yCur, sW, 18, _
        HexToRgbV18("4F46E5"), HexToRgbV18("6366F1"), HexToRgbV18("FFFFFF"), _
        "OnRibbonButtonClickV18", "MACRO:Open_Quick_Popup_Window_V18", 0.16, False, 8
    yCur = yCur + 20

    bW3 = (sW - 4) / 3
    MakeBtnV18 wsIn, "GD_SIDE_DESK_B", "Billing", sLeft, yCur, bW3, 16, _
        HexToRgbV18(IIf(deskMode = "BILLING", "2563EB", "1E293B")), HexToRgbV18(IIf(deskMode = "BILLING", "60A5FA", "334155")), HexToRgbV18(IIf(deskMode = "BILLING", "FFFFFF", "CBD5E1")), _
        "OnRibbonButtonClickV18", "DESK:BILLING", 0.16, False, 7.5
    MakeBtnV18 wsIn, "GD_SIDE_DESK_G", "Godown", sLeft + bW3 + 2, yCur, bW3, 16, _
        HexToRgbV18(IIf(deskMode = "GODOWN", "059669", "1E293B")), HexToRgbV18(IIf(deskMode = "GODOWN", "34D399", "334155")), HexToRgbV18(IIf(deskMode = "GODOWN", "FFFFFF", "CBD5E1")), _
        "OnRibbonButtonClickV18", "DESK:GODOWN", 0.16, False, 7.5
    MakeBtnV18 wsIn, "GD_SIDE_DESK_T", "Gate", sLeft + 2 * (bW3 + 2), yCur, bW3, 16, _
        HexToRgbV18(IIf(deskMode = "GATE", "D97706", "1E293B")), HexToRgbV18(IIf(deskMode = "GATE", "FBBF24", "334155")), HexToRgbV18(IIf(deskMode = "GATE", "FFFFFF", "CBD5E1")), _
        "OnRibbonButtonClickV18", "DESK:GATE", 0.16, False, 7.5
    yCur = yCur + 18

    MakeBtnV18 wsIn, "GD_SIDE_ROLE", "Role: " & roleLbl, sLeft, yCur, sW, 16, _
        HexToRgbV18("1E293B"), HexToRgbV18("475569"), HexToRgbV18("93C5FD"), _
        "OnRibbonButtonClickV18", "MACRO:Cycle_Staff_Role_Preset_V18", 0.14, True, 7.5
    yCur = yCur + 19

    ' 2. ALL 22 WORKBOOK SHEETS
    sheetSpecs = Split( _
        "Quick Input [Alt+1]|Quick_Input;" & _
        "Route Plan & FG [Alt+2]|Route_Summary,Pending_Route_Summary;" & _
        "FG Pipeline & Ops [Alt+3]|FG_Stock_Master,Order_Production_Plan;" & _
        "Demand View [Alt+4]|Demand_View;" & _
        "Ops Radar & Reports|Ops_Radar_Reports;" & _
        "Row-Wise Demand [Alt+5]|Demand_Row_Wise;" & _
        "All Merged|All_Demands_Merged;" & _
        "All Individual|All_Demands_Individual;" & _
        "SAP Punch List [Alt+6]|OBD_Punch_Sheet;" & _
        "VL06O Reco [Alt+V]|Truck_Date_Reco,360_Full_Reconciliation;" & _
        "Product Tally|Product_Tally;" & _
        "Partial Materials|Partial_Reduced_Materials;" & _
        "Dispatch Register|Dispatch_Reg_Summary,Dispatch_Reg_Details;" & _
        "Loading Floor [Alt+9]|Loading_Floor_Guard;" & _
        "Bay Sequence Planner|Loading_Sequence;" & _
        "Freight & Billing [Alt+0]|Freight_Settlement_Ledger;" & _
        "Master Sheet (Veh/DR)|Master_Sheet,Vehicle_Master;" & _
        "Self-Builder Studio|Self_Builder_Studio;" & _
        "Demand Archive [Alt+7]|Demand_Archive;" & _
        "Daily Summary [Alt+Y]|Daily_Vehicle_Summary;" & _
        "Remaining Balance [Alt+R]|Remaining_Open_Balance;" & _
        "Pending Orders [Alt+8]|Cleaned_Data", ";")

    For i = 0 To UBound(sheetSpecs)
        pts = Split(sheetSpecs(i), "|")
        isFocus = IsSheetHighlightedForDeskV18(deskMode, Split(pts(1), ",")(0))
        If i = 0 Then
            bgH = IIf(isSap, "0070F2", "2563EB"): bdH = "60A5FA": fgH = "FFFFFF"
        ElseIf isFocus Then
            bgH = IIf(isSap, "283B4F", "1E293B"): bdH = IIf(isSap, "3B526B", "334155"): fgH = "E2E8F0"
        Else
            bgH = "0F172A": bdH = "1E293B": fgH = "64748B"
        End If
        MakeBtnV18 wsIn, "GD_SIDE_SH_" & i, pts(0), sLeft, yCur, sW, 15.5, _
            HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), _
            "OnRibbonButtonClickV18", "SHEET:" & pts(1), 0.14, True, 8
        yCur = yCur + 17
    Next i
    yCur = yCur + 4

    ' 3. ALL BOTTOM SIDEBAR UTILITIES (16 ITEMS)
    utilSpecs = Split( _
        "Quick Search [Ctrl+K]|MACRO:Quick_Search_Anywhere_V18|D;" & _
        "T-Code Search [F9]|MACRO:Open_SAP_TCode_Search_V18|F1;" & _
        "Admin & Health Check|MACRO:Run_Daily_Audit_Health_Check_V18|DP;" & _
        "Archive Backups|MACRO:Peek_Date_Backup_Workspace_V18|D;" & _
        "Print & Challan Studio|MACRO:Open_Print_Studio_Menu_V18|D;" & _
        "Brand, Stamp & Sign|MACRO:Configure_Brand_Firm_Title_V18|D;" & _
        "EOD Closing Wizard|MACRO:Run_EOD_Closing_Wizard_V18|DE;" & _
        "Apply All & Sync Live|MACRO:Apply_All_Logic_And_Sync_Everything|DE;" & _
        "Export Workbook (.xlsm)|MACRO:Save_Full_Workbook_Copy_V18|D;" & _
        "User Guide & Keys [F1]|MACRO:Show_User_Guide_Complete_V18|A;" & _
        "Supervisor PIN Guard|MACRO:Manage_Supervisor_Pin_V18|D;" & _
        "SAP Latest Look [F8]|VIEW:sap|F1;" & _
        "Excel View [Ctrl+Sh+E]|VIEW:excel|G;" & _
        "Themes & Size / Zoom|MACRO:Select_Excel_Theme_Zoom_V18|D;" & _
        "Reset / Clear Form|MACRO:Clear_Quick_Input_Fast_V18|D;" & _
        "Start New Day|MACRO:Start_New_Day_With_Auto_Backup|DR", ";")

    For i = 0 To UBound(utilSpecs)
        pts = Split(utilSpecs(i), "|")
        StyleToPaletteV18 pts(2), bgH, bdH, fgH
        MakeBtnV18 wsIn, "GD_SIDE_UT_" & i, pts(0), sLeft, yCur, sW, 15.5, _
            HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), _
            "OnRibbonButtonClickV18", pts(1), 0.14, True, 8
        yCur = yCur + 17
    Next i
End Sub

Public Sub Render_Ditto_DateBar_V18(ByVal wsIn As Worksheet)
    Dim dtTxt As String, slotNo As String, xPos As Double, yTop As Double, dLeft As Double
    Dim prevBtn As Double, lblW As Double, i As Long, bW As Double, bTxt As String
    dtTxt = Trim(CStr(wsIn.Range("F26").Value))
    If dtTxt = "" Then dtTxt = "Today (" & Format(Date, "dd.mm.yyyy") & ")"
    slotNo = Trim(CStr(wsIn.Range("A35").Value)): If slotNo = "" Then slotNo = "1"

    wsIn.Rows(4).RowHeight = 25
    With wsIn.Range("D4:R4")
        .ClearContents: .Interior.Color = RGB(254, 249, 195)
        .Borders.LineStyle = xlNone
        .Borders(xlEdgeTop).LineStyle = xlContinuous: .Borders(xlEdgeTop).Color = RGB(253, 224, 71)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous: .Borders(xlEdgeBottom).Color = RGB(245, 158, 11)
    End With
    dLeft = wsIn.Range("D4").Left + 4
    yTop = wsIn.Rows(4).Top + 3.5

    MakeBtnV18 wsIn, "GD_RIB_DATE_TAG", "DATE WORKSPACE: " & dtTxt, dLeft, yTop, 195, 18, _
        HexToRgbV18("FEF3C7"), HexToRgbV18("F59E0B"), HexToRgbV18("92400E"), _
        "OnRibbonButtonClickV18", "DATE:PICK", 0.18, True, 8
    xPos = dLeft + 200
    MakeBtnV18 wsIn, "GD_RIB_DATE_PREV", "< Prev", xPos, yTop, 48, 18, HexToRgbV18("FFFFFF"), HexToRgbV18("D97706"), HexToRgbV18("78350F"), "OnRibbonButtonClickV18", "DATE:PREV", 0.18, False, 8
    xPos = xPos + 51
    MakeBtnV18 wsIn, "GD_RIB_DATE_PICK", "Set Date", xPos, yTop, 56, 18, HexToRgbV18("FFFFFF"), HexToRgbV18("D97706"), HexToRgbV18("78350F"), "OnRibbonButtonClickV18", "DATE:PICK", 0.18, False, 8
    xPos = xPos + 59
    MakeBtnV18 wsIn, "GD_RIB_DATE_NEXT", "Next >", xPos, yTop, 48, 18, HexToRgbV18("FFFFFF"), HexToRgbV18("D97706"), HexToRgbV18("78350F"), "OnRibbonButtonClickV18", "DATE:NEXT", 0.18, False, 8
    xPos = xPos + 51
    MakeBtnV18 wsIn, "GD_RIB_DATE_TOD", "Wapas Today", xPos, yTop, 74, 18, HexToRgbV18("0F172A"), HexToRgbV18("334155"), HexToRgbV18("FFFFFF"), "OnRibbonButtonClickV18", "DATE:TODAY", 0.18, False, 8
    xPos = xPos + 78
    MakeBtnV18 wsIn, "GD_RIB_DATE_PEEK", "Peek Backup", xPos, yTop, 76, 18, HexToRgbV18("FFF7ED"), HexToRgbV18("EA580C"), HexToRgbV18("9A3412"), "OnRibbonButtonClickV18", "MACRO:Peek_Date_Backup_Workspace_V18", 0.18, False, 8

    ' Right side of Row 4: Live Draft 1 / Draft 2 / Draft 3 Switcher
    xPos = wsIn.Range("R4").Left + wsIn.Range("R4").Width - 4
    For i = 3 To 1 Step -1
        bW = 54
        xPos = xPos - bW
        bTxt = "Draft " & i
        MakeBtnV18 wsIn, "GD_RIB_DRF_" & i, bTxt, xPos, yTop, bW, 18, _
            HexToRgbV18(IIf(CStr(i) = slotNo, "0F172A", "FFFFFF")), _
            HexToRgbV18(IIf(CStr(i) = slotNo, "0F172A", "CBD5E1")), _
            HexToRgbV18(IIf(CStr(i) = slotNo, "FFFFFF", "334155")), _
            "OnRibbonButtonClickV18", "DRAFT:" & i, 0.18, False, 8
        xPos = xPos - 3
    Next i
End Sub

Public Sub Render_Ditto_SheetTabsRow2_V18(ByVal wsIn As Worksheet, ByVal isSap As Boolean)
    Dim tabPg As String, tabArr() As String, pts() As String, bgH As String, bdH As String, fgH As String
    Dim xPos As Double, yTop As Double, bW As Double, i As Long

    tabPg = Trim(CStr(wsIn.Range("A33").Value)): If tabPg <> "2" Then tabPg = "1"
    wsIn.Rows(2).RowHeight = 26
    With wsIn.Range("D2:R2")
        .ClearContents: .Interior.Color = RGB(255, 255, 255)
        .Borders.LineStyle = xlNone: .Borders(xlEdgeBottom).LineStyle = xlContinuous: .Borders(xlEdgeBottom).Color = RGB(226, 232, 240)
    End With

    If tabPg = "1" Then
        If isSap Then
            tabArr = Split("ZQI01 Quick|SHEET:Quick_Input|F1;ZRP02 Route|SHEET:Route_Summary|W;MB52 FG Ops|SHEET:FG_Stock_Master|W;VL01N Demand|SHEET:Demand_View|W;ZOPR Radar|SHEET:Ops_Radar_Reports|W;VA05 Row-Wise|SHEET:Demand_Row_Wise|W;ZMRG Merged|SHEET:All_Demands_Merged|W;ZIND Indiv|SHEET:All_Demands_Individual|W;VL10B Punch|SHEET:OBD_Punch_Sheet|W;VL06O Reco|SHEET:Truck_Date_Reco,360_Full_Reconciliation|W;ZTLY Tally|SHEET:Product_Tally|W;More 12-22 >>|TABPAGE:2|F2", ";")
        Else
            tabArr = Split("Quick Input|SHEET:Quick_Input|B;Route Plan|SHEET:Route_Summary|W;FG & Ops|SHEET:FG_Stock_Master|W;Demand View|SHEET:Demand_View|W;Ops Radar|SHEET:Ops_Radar_Reports|W;Row-Wise|SHEET:Demand_Row_Wise|W;All Merged|SHEET:All_Demands_Merged|W;All Indiv|SHEET:All_Demands_Individual|W;SAP Punch|SHEET:OBD_Punch_Sheet|W;VL06O Reco|SHEET:Truck_Date_Reco,360_Full_Reconciliation|W;Prod Tally|SHEET:Product_Tally|W;More 12-22 >>|TABPAGE:2|I", ";")
        End If
    Else
        tabArr = Split("<< Tabs 1-11|TABPAGE:1|I;Partial Mat.|SHEET:Partial_Reduced_Materials|W;Dispatch Reg.|SHEET:Dispatch_Reg_Summary,Dispatch_Reg_Details|W;Loading Floor|SHEET:Loading_Floor_Guard|W;Bay Seq|SHEET:Loading_Sequence|W;Freight|SHEET:Freight_Settlement_Ledger|W;Master Sheet|SHEET:Master_Sheet,Vehicle_Master|W;Self-Builder|SHEET:Self_Builder_Studio|W;Archive|SHEET:Demand_Archive|W;Daily Sum|SHEET:Daily_Vehicle_Summary|W;Rem Balance|SHEET:Remaining_Open_Balance|W;Pending Data|SHEET:Cleaned_Data|W", ";")
    End If

    xPos = wsIn.Range("D2").Left + 4: yTop = wsIn.Rows(2).Top + 3.5
    bW = (wsIn.Range("D2:R2").Width - 8 - UBound(tabArr) * 3) / (UBound(tabArr) + 1)
    If bW > 100 Then bW = 100
    For i = 0 To UBound(tabArr)
        pts = Split(tabArr(i), "|")
        StyleToPaletteV18 pts(2), bgH, bdH, fgH
        MakeBtnV18 wsIn, "GD_RIB_STAB_" & i, pts(0), xPos, yTop, bW, 19, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", pts(1), 0.18, False, 8
        xPos = xPos + bW + 3
    Next i
End Sub

Public Sub Render_Ditto_Standard_ShellV18(ByVal wsIn As Worksheet)
    Dim i As Long, cmdArr() As String, pts() As String, bgH As String, bdH As String, fgH As String
    Dim xPos As Double, yTop As Double, bW As Double, lblTxt As String, deskMode As String

    On Error Resume Next
    For i = wsIn.Shapes.Count To 1 Step -1
        If Left(UCase(wsIn.Shapes(i).Name), 7) = "GD_RIB_" Or Left(UCase(wsIn.Shapes(i).Name), 8) = "GD_SIDE_" Then wsIn.Shapes(i).Delete
    Next i
    On Error GoTo 0

    Call Render_Ditto_SidebarV18(wsIn, False)

    wsIn.Rows(1).RowHeight = 26
    With wsIn.Range("D1:R1")
        .ClearContents: .Interior.Color = RGB(255, 255, 255)
        .Borders.LineStyle = xlNone: .Borders(xlEdgeBottom).LineStyle = xlContinuous: .Borders(xlEdgeBottom).Color = RGB(226, 232, 240)
    End With
    deskMode = UCase(Trim(CStr(wsIn.Range("A32").Value))): If deskMode = "" Then deskMode = "BILLING"
    wsIn.Range("D1").Value = "Operations / Quick Input  [" & deskMode & "]"
    wsIn.Range("D1").Font.Name = "Calibri": wsIn.Range("D1").Font.Size = 10.5: wsIn.Range("D1").Font.Bold = True: wsIn.Range("D1").Font.Color = RGB(15, 23, 42): wsIn.Range("D1").IndentLevel = 1

    cmdArr = Split("SAP Latest|VIEW:sap|F1;Excel View|VIEW:excel|M;Table Flex|ACTION:FITSCREEN|T;Popup [F4]|MACRO:Open_Quick_Popup_Window_V18|I;Search [Ctrl+K]|MACRO:Quick_Search_Anywhere_V18|S;T-Code [F9]|MACRO:Open_SAP_TCode_Search_V18|I;Audit|MACRO:Run_Daily_Audit_Health_Check_V18|R;Challan|MACRO:Print_Delivery_Challan_V18|W;Skipped|MACRO:Find_Skipped_Open_Orders_V18|A;VL06O Reco|MACRO:Run_SAP_VL06O_Reconciliation|B;Size/Zoom|MACRO:Select_Excel_Theme_Zoom_V18|S;Import Pending|MACRO:Import_Pending_Order_File|BL", ";")
    xPos = wsIn.Range("R1").Left + wsIn.Range("R1").Width - 4
    yTop = wsIn.Rows(1).Top + 3.5
    For i = UBound(cmdArr) To 0 Step -1
        pts = Split(cmdArr(i), "|"): lblTxt = pts(0)
        bW = Application.Max(46, Len(lblTxt) * 5 + 11)
        xPos = xPos - bW
        StyleToPaletteV18 pts(2), bgH, bdH, fgH
        MakeBtnV18 wsIn, "GD_RIB_STD_" & i, lblTxt, xPos, yTop, bW, 19, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", pts(1), 0.18, False, 7.8
        xPos = xPos - 3
    Next i

    Call Render_Ditto_SheetTabsRow2_V18(wsIn, False)
    Call Render_Ditto_DateBar_V18(wsIn)
End Sub

Public Sub Render_Ditto_Sap_ShellV18(ByVal wsIn As Worksheet)
    Dim i As Long, cmdArr() As String, pts() As String, bgH As String, bdH As String, fgH As String
    Dim xPos As Double, yTop As Double, bW As Double, lblTxt As String

    On Error Resume Next
    For i = wsIn.Shapes.Count To 1 Step -1
        If Left(UCase(wsIn.Shapes(i).Name), 7) = "GD_RIB_" Or Left(UCase(wsIn.Shapes(i).Name), 8) = "GD_SIDE_" Then wsIn.Shapes(i).Delete
    Next i
    On Error GoTo 0

    Call Render_Ditto_SidebarV18(wsIn, True)

    wsIn.Rows(1).RowHeight = 27
    With wsIn.Range("D1:R1")
        .ClearContents: .Interior.Color = RGB(29, 45, 62)
        .Borders.LineStyle = xlNone: .Borders(xlEdgeBottom).LineStyle = xlContinuous: .Borders(xlEdgeBottom).Color = RGB(0, 112, 242)
    End With
    MakeBtnV18 wsIn, "GD_RIB_SAP_BADGE", "SAP Horizon", wsIn.Range("D1").Left + 4, wsIn.Rows(1).Top + 4, 78, 19, HexToRgbV18("0070F2"), HexToRgbV18("0057C2"), HexToRgbV18("FFFFFF"), "OnRibbonButtonClickV18", "SHEET:Quick_Input", 0.18, True, 8
    MakeBtnV18 wsIn, "GD_RIB_SAP_TCODE", "TA: ZQI01 | T-Code [F9]", wsIn.Range("D1").Left + 86, wsIn.Rows(1).Top + 4, 140, 19, HexToRgbV18("283B4F"), HexToRgbV18("62A8FF"), HexToRgbV18("E2ECF7"), "OnRibbonButtonClickV18", "MACRO:Open_SAP_TCode_Search_V18", 0.18, False, 8

    cmdArr = Split("Standard UI|VIEW:standard|F2;Excel View|VIEW:excel|M;Popup [F4]|MACRO:Open_Quick_Popup_Window_V18|F1;Search [Ctrl+K]|MACRO:Quick_Search_Anywhere_V18|F2;Audit|MACRO:Run_Daily_Audit_Health_Check_V18|A;Challan|MACRO:Print_Delivery_Challan_V18|W;VL06O Reco|MACRO:Run_SAP_VL06O_Reconciliation|F2;Post Save|MACRO:Save_Current_Demand_Record|M;Fit Screen|ACTION:FITSCREEN|S;Import [VA01]|MACRO:Import_Pending_Order_File|F1", ";")
    xPos = wsIn.Range("R1").Left + wsIn.Range("R1").Width - 4
    yTop = wsIn.Rows(1).Top + 4
    For i = UBound(cmdArr) To 0 Step -1
        pts = Split(cmdArr(i), "|"): lblTxt = pts(0)
        bW = Application.Max(46, Len(lblTxt) * 5 + 11)
        xPos = xPos - bW
        StyleToPaletteV18 pts(2), bgH, bdH, fgH
        MakeBtnV18 wsIn, "GD_RIB_SAP_" & i, lblTxt, xPos, yTop, bW, 19, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", pts(1), 0.18, False, 7.8
        xPos = xPos - 3
    Next i

    Call Render_Ditto_SheetTabsRow2_V18(wsIn, True)
    Call Render_Ditto_DateBar_V18(wsIn)
End Sub

Public Sub Render_Ditto_Child_Nav_V18(ByVal ws As Worksheet)
    Dim m As String, tabPg As String, isSap As Boolean, isEx As Boolean
    Dim tabArr() As String, cmdArr() As String, pts() As String
    Dim i As Long, xPos As Double, y1 As Double, y2 As Double, y3 As Double, bW As Double
    Dim bgH As String, bdH As String, fgH As String, styKey As String
    Dim shKey As String, actKey As String, isCur As Boolean, lblTxt As String, deskMode As String

    Clear_Child_Sheet_Nav_V18 ws
    On Error Resume Next
    If UCase(ws.Name) = "QUICK_INPUT" Then Exit Sub
    With ThisWorkbook.Worksheets("Quick_Input")
        m = UCase(Trim(CStr(.Range("A30").Value)))
        tabPg = Trim(CStr(.Range("A33").Value))
        deskMode = UCase(Trim(CStr(.Range("A32").Value)))
    End With
    If m <> "EXCEL" And m <> "SAP" Then m = "STANDARD"
    If tabPg <> "2" Then tabPg = "1"
    If deskMode = "" Then deskMode = "BILLING"
    isSap = (m = "SAP"): isEx = (m = "EXCEL")

    ws.Rows(1).RowHeight = 64
    ws.Rows(1).VerticalAlignment = xlBottom
    y1 = 2: y2 = 22: y3 = 42: xPos = 4

    MakeBtnV18 ws, "GD_CHILDNAV_HOME", IIf(isSap, "< ZQI01 Home [Ctrl+Q]", "< App Home [Ctrl+Q]"), xPos, y1, 114, 17, _
        HexToRgbV18(IIf(isSap, "0070F2", IIf(isEx, "217346", "0F172A"))), HexToRgbV18(IIf(isSap, "0057C2", IIf(isEx, "145331", "334155"))), HexToRgbV18("FFFFFF"), _
        "OnRibbonButtonClickV18", "SHEET:Quick_Input", 0.18, True, 8
    ws.Shapes("GD_CHILDNAV_HOME").Placement = 3: xPos = xPos + 117

    MakeBtnV18 ws, "GD_CHILDNAV_SRCH", "Search [Ctrl+K]", xPos, y1, 76, 17, HexToRgbV18("F8FAFC"), HexToRgbV18("94A3B8"), HexToRgbV18("0F172A"), "OnRibbonButtonClickV18", "MACRO:Quick_Search_Anywhere_V18", 0.18, False, 8
    ws.Shapes("GD_CHILDNAV_SRCH").Placement = 3: xPos = xPos + 79

    MakeBtnV18 ws, "GD_CHILDNAV_TCODE", "T-Code [F9]", xPos, y1, 62, 17, HexToRgbV18("EEF2FF"), HexToRgbV18("6366F1"), HexToRgbV18("3730A3"), "OnRibbonButtonClickV18", "MACRO:Open_SAP_TCode_Search_V18", 0.18, False, 8
    ws.Shapes("GD_CHILDNAV_TCODE").Placement = 3: xPos = xPos + 65

    If tabPg = "1" Then
        tabArr = Split("Route Plan|Route_Summary;FG Ops|FG_Stock_Master;Demand|Demand_View;Ops Radar|Ops_Radar_Reports;Row-Wise|Demand_Row_Wise;Merged|All_Demands_Merged;Indiv|All_Demands_Individual;SAP Punch|OBD_Punch_Sheet;VL06O|Truck_Date_Reco,360_Full_Reconciliation;Tally|Product_Tally", ";")
    Else
        tabArr = Split("Partial|Partial_Reduced_Materials;Dispatch Reg|Dispatch_Reg_Summary;Loading Floor|Loading_Floor_Guard;Bay Seq|Loading_Sequence;Freight|Freight_Settlement_Ledger;Master|Master_Sheet,Vehicle_Master;Self-Bld|Self_Builder_Studio;Archive|Demand_Archive;Daily Sum|Daily_Vehicle_Summary;Rem Bal|Remaining_Open_Balance;Pending|Cleaned_Data", ";")
    End If

    shKey = UCase(ws.Name)
    For i = 0 To UBound(tabArr)
        pts = Split(tabArr(i), "|")
        lblTxt = pts(0): actKey = pts(1)
        isCur = (InStr(1, "," & UCase(actKey) & ",", "," & shKey & ",") > 0)
        styKey = IIf(isCur, IIf(isSap, "F1", IIf(isEx, "G", "I")), IIf(isSap, "F2", "W"))
        StyleToPaletteV18 styKey, bgH, bdH, fgH
        bW = Application.Max(52, Len(lblTxt) * 5.2 + 12)
        MakeBtnV18 ws, "GD_CHILDNAV_TAB_" & i, lblTxt, xPos, y1, bW, 17, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", "SHEET:" & actKey, 0.16, False, 7.8
        ws.Shapes("GD_CHILDNAV_TAB_" & i).Placement = 3: xPos = xPos + bW + 3
    Next i

    MakeBtnV18 ws, "GD_CHILDNAV_PG", IIf(tabPg = "1", "Tabs 12-22 >>", "<< Tabs 1-11"), xPos, y1, 70, 17, HexToRgbV18("EEF2FF"), HexToRgbV18("6366F1"), HexToRgbV18("3730A3"), "OnRibbonButtonClickV18", "TABPAGE:" & IIf(tabPg = "1", "2", "1"), 0.16, False, 7.8
    ws.Shapes("GD_CHILDNAV_PG").Placement = 3

    ' Tier 2: Direct Operational & Full Print Studio Action Deck
    cmdArr = Split("Popup [F4]|MACRO:Open_Quick_Popup_Window_V18|I;Generate|MACRO:Run_Demand_In_Typed_Sequence|G;Save|MACRO:Save_Current_Demand_Record|M;A4 Print/50%|MACRO:Print_Demand_A4_Menu_V18|A;Rule 55 Challan|MACRO:Print_Delivery_Challan_V18|B;A5 Challan|MACRO:Print_A5_Gate_Challan_V18|BL;Party Slips|MACRO:Print_Party_Delivery_Slips_V18|T;Bay Seq LIFO|MACRO:Build_Loading_Sequence_Manifest_V18|I;Export PDF|MACRO:Export_Active_Sheet_PDF_V18|G;VL06O Reco|MACRO:Run_SAP_VL06O_Reconciliation|B;Audit|MACRO:Run_Daily_Audit_Health_Check_V18|R;Apply & Sync|MACRO:Apply_All_Logic_And_Sync_Everything|T;Fit Screen|ACTION:FITSCREEN|S", ";")
    xPos = 4
    For i = 0 To UBound(cmdArr)
        pts = Split(cmdArr(i), "|")
        StyleToPaletteV18 pts(2), bgH, bdH, fgH
        bW = Application.Max(48, Len(pts(0)) * 5 + 10)
        MakeBtnV18 ws, "GD_CHILDNAV_CMD_" & i, pts(0), xPos, y2, bW, 17, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", pts(1), 0.16, False, 7.6
        ws.Shapes("GD_CHILDNAV_CMD_" & i).Placement = 3: xPos = xPos + bW + 3
    Next i

    ' Tier 3: View Mode + Desk Mode + Date Controls
    cmdArr = Split("App View|VIEW:standard|S;SAP Horizon|VIEW:sap|F1;Excel View|VIEW:excel|M;Billing|DESK:BILLING|W;Godown|DESK:GODOWN|W;Gate|DESK:GATE|W;< Prev Day|DATE:PREV|A;Pick Date|DATE:PICK|A;Next Day >|DATE:NEXT|A;Today|DATE:TODAY|D;Guide [F1]|MACRO:Show_User_Guide_Complete_V18|S;Export .xlsm|MACRO:Save_Full_Workbook_Copy_V18|G", ";")
    xPos = 4
    For i = 0 To UBound(cmdArr)
        pts = Split(cmdArr(i), "|"): lblTxt = pts(0): actKey = pts(1): styKey = pts(2)
        If Left(actKey, 5) = "VIEW:" And UCase(Mid(actKey, 6)) = m Then styKey = IIf(isSap, "F1", IIf(isEx, "G", "BL"))
        If Left(actKey, 5) = "DESK:" And UCase(Mid(actKey, 6)) = deskMode Then styKey = "BL"
        StyleToPaletteV18 styKey, bgH, bdH, fgH
        bW = Application.Max(52, Len(lblTxt) * 5.2 + 12)
        MakeBtnV18 ws, "GD_CHILDNAV_T3_" & i, lblTxt, xPos, y3, bW, 17, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", actKey, 0.16, False, 7.5
        ws.Shapes("GD_CHILDNAV_T3_" & i).Placement = 3: xPos = xPos + bW + 3
    Next i
    On Error GoTo 0
End Sub

Public Function HasChildNavV18(ByVal ws As Worksheet) As Boolean
    Dim s As Shape
    On Error Resume Next
    Set s = ws.Shapes("GD_CHILDNAV_HOME")
    HasChildNavV18 = (Not s Is Nothing)
    On Error GoTo 0
End Function

Public Sub SyncActiveSheetAppShellV18(Optional ByVal forceChrome As Boolean = False)
    Dim m As String, wsAct As Worksheet
    On Error Resume Next
    Set wsAct = ActiveSheet
    If wsAct Is Nothing Then Exit Sub
    m = UCase(Trim(CStr(ThisWorkbook.Worksheets("Quick_Input").Range("A30").Value)))
    If m <> "EXCEL" And m <> "SAP" Then m = "STANDARD"
    Call ApplyChromeModeV18((m <> "EXCEL"), forceChrome)
    If UCase(wsAct.Name) = "QUICK_INPUT" Then
        Call Clear_Child_Sheet_Nav_V18(wsAct)
    Else
        If forceChrome Or (Not HasChildNavV18(wsAct)) Then Call Render_Ditto_Child_Nav_V18(wsAct)
    End If
    On Error GoTo 0
End Sub

Public Sub Render_Print_Toolbar_Row2_V18(ByVal ws As Worksheet, ByVal btnSpecs As String)
    Dim i As Long, arr() As String, pts() As String, bgH As String, bdH As String, fgH As String
    Dim xPos As Double, yTop As Double, bW As Double, nm As String
    On Error Resume Next
    For i = ws.Shapes.Count To 1 Step -1
        nm = UCase(ws.Shapes(i).Name)
        If Left(nm, 7) = "GD_PRT_" Then ws.Shapes(i).Delete
    Next i
    ws.Rows(2).RowHeight = 26
    With ws.Range("A2:M2")
        .ClearContents: .Interior.Color = RGB(241, 245, 249)
        .Borders.LineStyle = xlNone
        .Borders(xlEdgeBottom).LineStyle = xlContinuous: .Borders(xlEdgeBottom).Color = RGB(203, 213, 225)
    End With
    arr = Split(btnSpecs, ";")
    xPos = 4: yTop = ws.Rows(2).Top + 3.5
    For i = 0 To UBound(arr)
        pts = Split(arr(i), "|")
        StyleToPaletteV18 pts(2), bgH, bdH, fgH
        bW = Application.Max(68, Len(pts(0)) * 5.4 + 14)
        MakeBtnV18 ws, "GD_PRT_" & i, pts(0), xPos, yTop, bW, 19, HexToRgbV18(bgH), HexToRgbV18(bdH), HexToRgbV18(fgH), "OnRibbonButtonClickV18", pts(1), 0.18, True, 8
        ws.Shapes("GD_PRT_" & i).Placement = 3
        xPos = xPos + bW + 4
    Next i
    On Error GoTo 0
End Sub

Public Sub SafePrintPreviewSheetV18(ByVal ws As Worksheet, Optional ByVal printAreaAddr As String = "")
    On Error Resume Next
    If printAreaAddr <> "" Then ws.PageSetup.PrintArea = printAreaAddr
    ws.Activate
    Call SyncActiveSheetAppShellV18(True)
    ws.PrintPreview
    Call SyncActiveSheetAppShellV18(True)
    On Error GoTo 0
End Sub

Public Sub Handle_Ditto_Ribbon_Click_V18()
    Dim wb As Workbook, wsIn As Worksheet, wsAct As Worksheet
    Dim cName As String, act As String, tgt As String, r As Long, mCur As String
    Set wb = ThisWorkbook: Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input"): Set wsAct = ActiveSheet
    cName = CStr(Application.Caller)
    On Error Resume Next
    act = Trim(CStr(wsAct.Shapes(cName).AlternativeText))
    If act = "" Then act = Trim(CStr(wsIn.Shapes(cName).AlternativeText))
    On Error GoTo 0
    If act = "" Then Exit Sub

    If Left(act, 5) = "VIEW:" Then
        Switch_App_View_ModeV18 Mid(act, 6)
    ElseIf Left(act, 4) = "TAB:" Then
        Render_Excel_RibbonV18 wsIn, Mid(act, 5)
    ElseIf Left(act, 8) = "TABPAGE:" Then
        wsIn.Range("A33").Value = Mid(act, 9)
        mCur = UCase(Trim(CStr(wsIn.Range("A30").Value)))
        If UCase(wsAct.Name) = "QUICK_INPUT" Then
            If mCur = "SAP" Then Call Render_Ditto_SheetTabsRow2_V18(wsIn, True) Else Call Render_Ditto_SheetTabsRow2_V18(wsIn, False)
        Else
            Call Render_Ditto_Child_Nav_V18(wsAct)
        End If
    ElseIf Left(act, 5) = "DESK:" Then
        wsIn.Range("A32").Value = UCase(Mid(act, 6))
        mCur = UCase(Trim(CStr(wsIn.Range("A30").Value)))
        If UCase(wsAct.Name) = "QUICK_INPUT" Then
            If mCur = "SAP" Then Call Render_Ditto_Sap_ShellV18(wsIn) Else Call Render_Ditto_Standard_ShellV18(wsIn)
        Else
            Call Render_Ditto_Child_Nav_V18(wsAct)
        End If
    ElseIf Left(act, 5) = "DATE:" Then
        Call Shift_Workspace_Date_V18(Mid(act, 6))
    ElseIf Left(act, 6) = "DRAFT:" Then
        Call Switch_Draft_Slot_V18(CLng(Val(Mid(act, 7))))
    ElseIf Left(act, 6) = "SHEET:" Then
        Resolve_Or_Build_Sheet_V18 Mid(act, 7)
    ElseIf Left(act, 6) = "MACRO:" Then
        Application.Run Mid(act, 7)
    ElseIf act = "ACTION:FITSCREEN" Then
        FitSheetForCurrentScreenV18 wsAct, True
    ElseIf Left(act, 5) = "FLEX:" Then
        tgt = Mid(act, 6)
        If tgt = "ROW_PLUS" Or tgt = "ROW_MINUS" Then
            Dim dH As Double: dH = IIf(tgt = "ROW_PLUS", 3, -3)
            Dim stR As Long: stR = IIf(UCase(wsAct.Name) = "QUICK_INPUT", 13, 2)
            For r = stR To Application.Max(26, wsAct.Cells(wsAct.Rows.Count, 1).End(xlUp).Row)
                wsAct.Rows(r).RowHeight = Application.Max(18, Application.Min(60, wsAct.Rows(r).RowHeight + dH))
            Next r
        ElseIf tgt = "COL_PLUS" Or tgt = "COL_MINUS" Then
            Dim dC As Double: dC = IIf(tgt = "COL_PLUS", 2, -2)
            For r = 4 To 18
                wsAct.Columns(r).ColumnWidth = Application.Max(4, Application.Min(48, wsAct.Columns(r).ColumnWidth + dC))
            Next r
        ElseIf tgt = "FIT" Then
            FitSheetForCurrentScreenV18 wsAct, False
        ElseIf Left(tgt, 5) = "ZOOM_" Then
            On Error Resume Next: ActiveWindow.Zoom = Val(Mid(tgt, 6)): On Error GoTo 0
        End If
    End If
End Sub

Public Sub Preview_Active_Print_Sheet_V18()
    If ActiveSheet Is Nothing Then Exit Sub
    Call SafePrintPreviewSheetV18(ActiveSheet)
End Sub

Public Sub Export_Active_Sheet_PDF_V18()
    Dim ws As Worksheet, outPath As String
    If ActiveSheet Is Nothing Then Exit Sub
    Set ws = ActiveSheet
    outPath = ThisWorkbook.Path & "\" & ws.Name & "_" & Format(Now, "yyyymmdd_hhnn") & ".pdf"
    On Error GoTo ErrPdf
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=outPath, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    Call SyncActiveSheetAppShellV18(True)
    MsgBox "PDF export ho gayi hai (bina app buttons ke clean print):" & vbCrLf & outPath, vbInformation, "PDF Exported"
    Exit Sub
ErrPdf:
    Call SyncActiveSheetAppShellV18(True)
    MsgBox "PDF export error: " & Err.Description, vbExclamation
End Sub

Public Sub Open_Print_Studio_Menu_V18()
    Dim ans As String, canF As Boolean
    ans = Trim(SafeInputBoxV18( _
        "PRINT & CHALLAN STUDIO (100% Web App Design):" & vbCrLf & vbCrLf & _
        "1 = Rule 55 Delivery Challan & Dispatch Slip" & vbCrLf & _
        "2 = A5 Driver Gate-Pass & Barcode Challan" & vbCrLf & _
        "3 = A4 / Half-Page 50% / B&W Demand Print" & vbCrLf & _
        "4 = Party-Wise Delivery Slips (Cut-Here POD)" & vbCrLf & _
        "5 = Truck Loading Manifest & Bay Sequence (LIFO)", _
        "Print & Challan Studio", "1", canF))
    If canF Or ans = "" Then Exit Sub
    Select Case ans
        Case "1": Call Print_Delivery_Challan_V18
        Case "2": Call Print_A5_Gate_Challan_V18
        Case "3": Call Print_Demand_A4_Menu_V18
        Case "4": Call Print_Party_Delivery_Slips_V18
        Case "5": Call Build_Loading_Sequence_Manifest_V18
        Case Else: Call Print_Delivery_Challan_V18
    End Select
End Sub

Public Sub Print_Delivery_Challan_V18()
    Dim wb As Workbook, wsView As Worksheet, wsCh As Worksheet, firm As String, prevCalc As Long
    Dim dId As String, veh As String, clr As String, lastR As Long, r As Long, outR As Long
    Dim colRt As Long, colAG As Long, colDR As Long, colSO As Long, colPty As Long, pStart As Long, totCol As Long
    Dim obdNo As String, transp As String, drv As String, mob As String, capB As Long, pCol As Long, pSum As Double
    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Then MsgBox "Pehle kisi Demand ko Demand_View me kholein.", vbExclamation: Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    veh = Trim(CStr(wsView.Cells(1, 2).Value)): clr = Trim(CStr(wsView.Cells(2, 2).Value)): dId = Trim(CStr(wsView.Cells(2, 7).Value))
    If dId = "" Then MsgBox "Demand_View abhi khaali hai.", vbExclamation: Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrCh
    Call DetectDemandViewColsV18(wsView, colRt, colAG, colDR, colSO, colPty, pStart, totCol)
    Call GetLogisticsInfoForTruckV18(wb, wsView, veh, dId, obdNo, transp, drv, mob, capB)
    firm = Trim(CStr(GetOrCreateSheetV16(wb, "Quick_Input").Range("A34").Value)): If firm = "" Then firm = "PNPL DISPATCH"

    Set wsCh = GetOrCreateCleanSheetV16(wb, "Delivery_Challan_Print")
    wsCh.Range("A3:H3").Merge: wsCh.Range("A3").Value = firm & " - DELIVERY CHALLAN / GATE LOADING SLIP (RULE 55)"
    With wsCh.Range("A3:H3"): .Interior.Color = RGB(15, 23, 42): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Font.Size = 12: .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: End With
    wsCh.Rows(3).RowHeight = 26

    wsCh.Range("A4:H4").Value = Array("Gaadi No:", veh, "Demand ID:", dId, "Colour:", clr, "Printed:", Format(Now, "dd.mm.yyyy HH:nn"))
    wsCh.Range("A5:H5").Value = Array("SAP OBD:", obdNo, "Transporter:", transp, "Driver:", drv & IIf(mob <> "-", " (" & mob & ")", ""), "Weight Note:", "50 Kg / Bag")
    wsCh.Range("A4:H5").Font.Size = 9.5: wsCh.Range("A4:H5").Borders.LineStyle = xlContinuous
    wsCh.Range("A4:A5").Font.Bold = True: wsCh.Range("C4:C5").Font.Bold = True: wsCh.Range("E4:E5").Font.Bold = True: wsCh.Range("G4:G5").Font.Bold = True

    wsCh.Range("A7:H7").Value = Array("SR", "Route", "AG No", "DR Code", "Sales Order", "Farmer / Party Name", "Total Bags", "Weight (MT)")
    With wsCh.Range("A7:H7"): .Interior.Color = RGB(30, 41, 59): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Borders.LineStyle = xlContinuous: .HorizontalAlignment = xlCenter: End With
    wsCh.Rows(7).RowHeight = 22

    lastR = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row: outR = 7
    For r = 5 To lastR - 1
        If Trim(CStr(wsView.Cells(r, colDR).Value)) <> "" Then
            outR = outR + 1
            wsCh.Cells(outR, 1).Value = outR - 7: wsCh.Cells(outR, 2).Value = wsView.Cells(r, colRt).Value
            wsCh.Cells(outR, 3).Value = wsView.Cells(r, colAG).Value: wsCh.Cells(outR, 4).Value = wsView.Cells(r, colDR).Value
            wsCh.Cells(outR, 5).Value = wsView.Cells(r, colSO).Value: wsCh.Cells(outR, 6).Value = wsView.Cells(r, colPty).Value
            wsCh.Cells(outR, 7).Value = Val(wsView.Cells(r, totCol).Value)
            wsCh.Cells(outR, 8).Formula = "=ROUND(G" & outR & "*50/1000,2)": wsCh.Cells(outR, 8).NumberFormat = "0.00"
            wsCh.Range(wsCh.Cells(outR, 1), wsCh.Cells(outR, 8)).Borders.LineStyle = xlContinuous
            wsCh.Rows(outR).RowHeight = 20
        End If
    Next r
    If outR >= 8 Then
        outR = outR + 1
        wsCh.Cells(outR, 6).Value = "TOTAL DISPATCH": wsCh.Cells(outR, 7).Formula = "=SUM(G8:G" & (outR - 1) & ")"
        wsCh.Cells(outR, 8).Formula = "=SUM(H8:H" & (outR - 1) & ")": wsCh.Cells(outR, 8).NumberFormat = "0.00"
        With wsCh.Range("A" & outR & ":H" & outR): .Font.Bold = True: .Interior.Color = RGB(226, 232, 240): .Borders.LineStyle = xlContinuous: End With
    End If

    outR = outR + 2
    wsCh.Range("A" & outR & ":D" & outR).Merge: wsCh.Range("A" & outR).Value = "MATERIAL / SKU LOADING SUMMARY"
    With wsCh.Range("A" & outR & ":D" & outR): .Interior.Color = RGB(30, 58, 138): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
    outR = outR + 1
    wsCh.Range("A" & outR & ":D" & outR).Value = Array("Code", "Material Description", "Total Bags", "Weight (MT)")
    With wsCh.Range("A" & outR & ":D" & outR): .Interior.Color = RGB(241, 245, 249): .Font.Bold = True: .Borders.LineStyle = xlContinuous: End With
    For pCol = pStart To totCol - 1
        pSum = Application.Sum(wsView.Range(wsView.Cells(5, pCol), wsView.Cells(lastR - 1, pCol)))
        If pSum > 0 Then
            outR = outR + 1
            wsCh.Range("A" & outR & ":D" & outR).Value = Array(wsView.Cells(3, pCol).Value, wsView.Cells(4, pCol).Value, pSum, Round(pSum * 50 / 1000, 2))
            wsCh.Cells(outR, 4).NumberFormat = "0.00": wsCh.Range("A" & outR & ":D" & outR).Borders.LineStyle = xlContinuous
        End If
    Next pCol

    outR = outR + 3
    wsCh.Cells(outR, 2).Value = "Prepared By (Billing)": wsCh.Cells(outR, 4).Value = "Godown Supervisor": wsCh.Cells(outR, 6).Value = "Authorised Sign / Driver"
    wsCh.Range("B" & outR & ",D" & outR & ",F" & outR).Font.Bold = True

    wsCh.Columns(1).ColumnWidth = 8: wsCh.Columns(2).ColumnWidth = 14: wsCh.Columns(3).ColumnWidth = 10
    wsCh.Columns(4).ColumnWidth = 14: wsCh.Columns(5).ColumnWidth = 16: wsCh.Columns(6).ColumnWidth = 30
    wsCh.Columns(7).ColumnWidth = 12: wsCh.Columns(8).ColumnWidth = 13
    With wsCh.PageSetup
        .Orientation = xlPortrait: .PaperSize = xlPaperA4: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .PrintArea = "$A$3:$H$" & outR
    End With
    wsCh.Rows(1).RowHeight = 64
    wsCh.Activate
    Call EndFastVbaV18(prevCalc)
    Call Render_Print_Toolbar_Row2_V18(wsCh, "Print Preview|MACRO:Preview_Active_Print_Sheet_V18|B;Export PDF|MACRO:Export_Active_Sheet_PDF_V18|G;A5 Gate Challan|MACRO:Print_A5_Gate_Challan_V18|BL;A4 Demand Print|MACRO:Print_Demand_A4_Menu_V18|I;Party Slips|MACRO:Print_Party_Delivery_Slips_V18|T;Bay Seq LIFO|MACRO:Build_Loading_Sequence_Manifest_V18|M;Pick Truck|MACRO:Preview_Saved_Demand|A")
    Call SyncActiveSheetAppShellV18(True)
    Exit Sub
ErrCh:
    Call EndFastVbaV18(prevCalc): MsgBox "Challan error: " & Err.Description, vbExclamation
End Sub

Public Sub Print_A5_Gate_Challan_V18()
    Dim wb As Workbook, wsView As Worksheet, wsA5 As Worksheet, firm As String, prevCalc As Long
    Dim dId As String, veh As String, clr As String, lastR As Long, r As Long, outR As Long
    Dim colRt As Long, colAG As Long, colDR As Long, colSO As Long, colPty As Long, pStart As Long, totCol As Long
    Dim obdNo As String, transp As String, drv As String, mob As String, capB As Long
    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Then MsgBox "Pehle Demand_View kholein.", vbExclamation: Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    veh = Trim(CStr(wsView.Cells(1, 2).Value)): clr = Trim(CStr(wsView.Cells(2, 2).Value)): dId = Trim(CStr(wsView.Cells(2, 7).Value))
    If dId = "" Then MsgBox "Demand_View khaali hai.", vbExclamation: Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrA5
    Call DetectDemandViewColsV18(wsView, colRt, colAG, colDR, colSO, colPty, pStart, totCol)
    Call GetLogisticsInfoForTruckV18(wb, wsView, veh, dId, obdNo, transp, drv, mob, capB)
    firm = Trim(CStr(GetOrCreateSheetV16(wb, "Quick_Input").Range("A34").Value)): If firm = "" Then firm = "PNPL DISPATCH"

    Set wsA5 = GetOrCreateCleanSheetV16(wb, "A5_Gate_Challan_Print")
    wsA5.Range("A3:E3").Merge: wsA5.Range("A3").Value = firm & " - A5 DRIVER GATE-PASS & TRIP CHALLAN"
    With wsA5.Range("A3:E3"): .Interior.Color = RGB(15, 23, 42): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Font.Size = 11: End With
    wsA5.Range("F3:G3").Merge: wsA5.Range("F3").Value = "*" & veh & "-" & clr & "*"
    With wsA5.Range("F3:G3"): .Interior.Color = RGB(248, 250, 252): .Font.Name = "Courier New": .Font.Bold = True: .Font.Size = 11: .HorizontalAlignment = xlCenter: .Borders.LineStyle = xlContinuous: End With

    wsA5.Range("A4:G4").Value = Array("GAADI:", veh & " [" & clr & "]", "DEMAND ID:", dId, "SAP OBD:", obdNo, Format(Now, "dd.mm.yyyy"))
    wsA5.Range("A5:G5").Value = Array("Driver:", drv, "Mobile:", mob, "Transporter:", transp, "Kanta Net: _____ MT")
    With wsA5.Range("A4:G5"): .Font.Size = 9.5: .Borders.LineStyle = xlContinuous: .Interior.Color = RGB(248, 250, 252): End With

    wsA5.Range("A7:G7").Value = Array("Stop #", "Route", "AG No", "DR Code", "Party / Dealer Name", "Total Bags", "Weight (MT)")
    With wsA5.Range("A7:G7"): .Interior.Color = RGB(30, 58, 138): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Borders.LineStyle = xlContinuous: End With

    lastR = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row: outR = 7
    For r = 5 To lastR - 1
        If Trim(CStr(wsView.Cells(r, colDR).Value)) <> "" Then
            outR = outR + 1
            wsA5.Cells(outR, 1).Value = "STOP " & (outR - 7): wsA5.Cells(outR, 2).Value = wsView.Cells(r, colRt).Value
            wsA5.Cells(outR, 3).Value = wsView.Cells(r, colAG).Value: wsA5.Cells(outR, 4).Value = wsView.Cells(r, colDR).Value
            wsA5.Cells(outR, 5).Value = wsView.Cells(r, colPty).Value: wsA5.Cells(outR, 6).Value = Val(wsView.Cells(r, totCol).Value)
            wsA5.Cells(outR, 7).Formula = "=ROUND(F" & outR & "*50/1000,2)": wsA5.Cells(outR, 7).NumberFormat = "0.00"
            wsA5.Range(wsA5.Cells(outR, 1), wsA5.Cells(outR, 7)).Borders.LineStyle = xlContinuous
        End If
    Next r
    If outR >= 8 Then
        outR = outR + 1
        wsA5.Cells(outR, 5).Value = "TOTAL GATE LOAD": wsA5.Cells(outR, 6).Formula = "=SUM(F8:F" & (outR - 1) & ")"
        wsA5.Cells(outR, 7).Formula = "=SUM(G8:G" & (outR - 1) & ")": wsA5.Cells(outR, 7).NumberFormat = "0.00"
        With wsA5.Range("A" & outR & ":G" & outR): .Font.Bold = True: .Interior.Color = RGB(226, 232, 240): .Borders.LineStyle = xlContinuous: End With
    End If
    outR = outR + 3
    wsA5.Range("A" & outR & ":G" & outR).Value = Array("Billing Sign", "", "Godown Supervisor", "", "Security Gate Out", "", "Driver Sign")
    wsA5.Range("A" & outR & ":G" & outR).Font.Bold = True
    wsA5.Columns(1).ColumnWidth = 10: wsA5.Columns(2).ColumnWidth = 13: wsA5.Columns(3).ColumnWidth = 10: wsA5.Columns(4).ColumnWidth = 12
    wsA5.Columns(5).ColumnWidth = 28: wsA5.Columns(6).ColumnWidth = 12: wsA5.Columns(7).ColumnWidth = 14
    With wsA5.PageSetup
        .Orientation = xlLandscape: .PaperSize = xlPaperA5: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .PrintArea = "$A$3:$G$" & outR
    End With
    wsA5.Rows(1).RowHeight = 64
    wsA5.Activate
    Call EndFastVbaV18(prevCalc)
    Call Render_Print_Toolbar_Row2_V18(wsA5, "Print A5 Preview|MACRO:Preview_Active_Print_Sheet_V18|BL;Export A5 PDF|MACRO:Export_Active_Sheet_PDF_V18|G;Rule 55 Challan|MACRO:Print_Delivery_Challan_V18|B;Party Cut-Slips|MACRO:Print_Party_Delivery_Slips_V18|T;Bay Seq LIFO|MACRO:Build_Loading_Sequence_Manifest_V18|I;A4 Demand Print|MACRO:Print_Demand_A4_Menu_V18|A")
    Call SyncActiveSheetAppShellV18(True)
    Exit Sub
ErrA5:
    Call EndFastVbaV18(prevCalc): MsgBox "A5 Challan error: " & Err.Description, vbExclamation
End Sub

Public Sub Print_Demand_A4_Menu_V18()
    Dim c As String, canF As Boolean
    c = Trim(SafeInputBoxV18("DEMAND PRINT DESIGN CHUNEIN:" & vbCrLf & "1 = A4 Full Color Sheet" & vbCrLf & "2 = A4 Crisp B&W (High-Contrast Laser)" & vbCrLf & "3 = Half-Page (50% A4 Auto-Fit with Cut Line)" & vbCrLf & "4 = Half-Page 50% B&W Print", "A4 Demand Print Studio", "1", canF))
    If canF Or c = "" Then Exit Sub
    Select Case c
        Case "2": Call Print_Demand_A4_Sheet_V18(True, False)
        Case "3": Call Print_Demand_A4_Sheet_V18(False, True)
        Case "4": Call Print_Demand_A4_Sheet_V18(True, True)
        Case Else: Call Print_Demand_A4_Sheet_V18(False, False)
    End Select
End Sub

Public Sub Print_Demand_A4_Color_V18(): Call Print_Demand_A4_Sheet_V18 False, False: End Sub
Public Sub Print_Demand_A4_BW_V18(): Call Print_Demand_A4_Sheet_V18 True, False: End Sub
Public Sub Print_Demand_Half50_V18(): Call Print_Demand_A4_Sheet_V18 False, True: End Sub

Public Sub Print_Demand_A4_Sheet_V18(Optional ByVal bwMode As Boolean = False, Optional ByVal halfPage As Boolean = False)
    Dim wb As Workbook, wsView As Worksheet, wsPrt As Worksheet, lastR As Long, lastC As Long, outR As Long, prevCalc As Long
    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Then MsgBox "Demand_View khaali hai.", vbExclamation: Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    lastR = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row
    lastC = wsView.Cells(4, wsView.Columns.Count).End(xlToLeft).Column
    If lastR < 5 Or lastC < 8 Then MsgBox "Demand_View me valid demand load karein.", vbExclamation: Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrA4
    Set wsPrt = GetOrCreateCleanSheetV16(wb, "Demand_A4_Print")
    wsView.Range(wsView.Cells(1, 1), wsView.Cells(lastR, lastC)).Copy Destination:=wsPrt.Range("A3")
    outR = 2 + lastR
    If bwMode Then
        With wsPrt.Range(wsPrt.Cells(3, 1), wsPrt.Cells(outR, lastC))
            .Interior.Color = RGB(255, 255, 255): .Font.Color = RGB(0, 0, 0): .Borders.LineStyle = xlContinuous
        End With
        With wsPrt.Range(wsPrt.Cells(6, 1), wsPrt.Cells(6, lastC))
            .Interior.Color = RGB(226, 232, 240): .Font.Bold = True
        End With
    End If
    If halfPage Then
        outR = outR + 2
        wsPrt.Range(wsPrt.Cells(outR, 1), wsPrt.Cells(outR, lastC)).Merge
        wsPrt.Cells(outR, 1).Value = "- - - - - - - - -  CUT / FOLD LINE (50% HALF-PAGE A4)  - - - - - - - - -"
        wsPrt.Cells(outR, 1).HorizontalAlignment = xlCenter: wsPrt.Cells(outR, 1).Font.Color = RGB(100, 116, 139): wsPrt.Cells(outR, 1).Font.Bold = True
    End If
    Call FastSheetLayoutAndPrintV18(wsPrt, "Demand_A4_Print", 2, 18)
    With wsPrt.PageSetup
        .Orientation = xlLandscape: .PaperSize = xlPaperA4: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .PrintArea = "$A$3:" & wsPrt.Cells(outR, lastC).Address
    End With
    wsPrt.Rows(1).RowHeight = 64
    wsPrt.Activate
    Call EndFastVbaV18(prevCalc)
    Call Render_Print_Toolbar_Row2_V18(wsPrt, "Print Preview|MACRO:Preview_Active_Print_Sheet_V18|B;Export PDF|MACRO:Export_Active_Sheet_PDF_V18|G;A4 Color|MACRO:Print_Demand_A4_Color_V18|I;B&W Laser|MACRO:Print_Demand_A4_BW_V18|S;Half-Page 50%|MACRO:Print_Demand_Half50_V18|A;A5 Challan|MACRO:Print_A5_Gate_Challan_V18|BL;Bay Seq LIFO|MACRO:Build_Loading_Sequence_Manifest_V18|M")
    Call SyncActiveSheetAppShellV18(True)
    Exit Sub
ErrA4:
    Call EndFastVbaV18(prevCalc): MsgBox "A4 Print error: " & Err.Description, vbExclamation
End Sub

Public Sub Print_Party_Delivery_Slips_V18()
    Dim wb As Workbook, wsView As Worksheet, wsSlp As Worksheet, firm As String, prevCalc As Long
    Dim dId As String, veh As String, clr As String, lastR As Long, r As Long, outR As Long, pCol As Long, q As Double, pBags As Double
    Dim colRt As Long, colAG As Long, colDR As Long, colSO As Long, colPty As Long, pStart As Long, totCol As Long
    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Then MsgBox "Demand_View khaali hai.", vbExclamation: Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    veh = Trim(CStr(wsView.Cells(1, 2).Value)): clr = Trim(CStr(wsView.Cells(2, 2).Value)): dId = Trim(CStr(wsView.Cells(2, 7).Value))
    If dId = "" Then MsgBox "Demand_View khaali hai.", vbExclamation: Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrSlp
    Call DetectDemandViewColsV18(wsView, colRt, colAG, colDR, colSO, colPty, pStart, totCol)
    firm = Trim(CStr(GetOrCreateSheetV16(wb, "Quick_Input").Range("A34").Value)): If firm = "" Then firm = "PNPL DISPATCH"
    Set wsSlp = GetOrCreateCleanSheetV16(wb, "Party_Delivery_Slips")
    lastR = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row: outR = 2

    For r = 5 To lastR - 1
        If Trim(CStr(wsView.Cells(r, colDR).Value)) <> "" Then
            outR = outR + 1
            wsSlp.Range("A" & outR & ":E" & outR).Merge
            wsSlp.Cells(outR, 1).Value = firm & " - DELIVERY PROOF SLIP #" & (r - 4) & "  |  Gaadi: " & veh & " (" & clr & ")"
            With wsSlp.Range("A" & outR & ":E" & outR): .Interior.Color = RGB(6, 95, 70): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            outR = outR + 1
            wsSlp.Range("A" & outR & ":E" & outR).Value = Array("Party:", wsView.Cells(r, colPty).Value, "DR / AG:", wsView.Cells(r, colDR).Value & " / " & wsView.Cells(r, colAG).Value, "SO: " & wsView.Cells(r, colSO).Value)
            wsSlp.Range("A" & outR & ":E" & outR).Font.Bold = True
            outR = outR + 1
            wsSlp.Range("A" & outR & ":E" & outR).Value = Array("Code", "Material Description", "Route", "Qty (Bags)", "Weight (MT)")
            With wsSlp.Range("A" & outR & ":E" & outR): .Interior.Color = RGB(241, 245, 249): .Font.Bold = True: .Borders.LineStyle = xlContinuous: End With
            pBags = 0
            For pCol = pStart To totCol - 1
                q = Val(wsView.Cells(r, pCol).Value)
                If q > 0 Then
                    outR = outR + 1: pBags = pBags + q
                    wsSlp.Range("A" & outR & ":E" & outR).Value = Array(wsView.Cells(3, pCol).Value, wsView.Cells(4, pCol).Value, wsView.Cells(r, colRt).Value, q, Round(q * 50 / 1000, 2))
                    wsSlp.Cells(outR, 5).NumberFormat = "0.00": wsSlp.Range("A" & outR & ":E" & outR).Borders.LineStyle = xlContinuous
                End If
            Next pCol
            outR = outR + 1
            wsSlp.Range("A" & outR & ":E" & outR).Value = Array("Receiver Sign:", "________________", "TOTAL:", pBags & " Bags", Round(pBags * 50 / 1000, 2) & " MT")
            wsSlp.Range("A" & outR & ":E" & outR).Font.Bold = True
            outR = outR + 1
            wsSlp.Range("A" & outR & ":E" & outR).Merge: wsSlp.Cells(outR, 1).Value = "- - - - - - -  CUT HERE  - - - - - - -"
            wsSlp.Cells(outR, 1).HorizontalAlignment = xlCenter: wsSlp.Cells(outR, 1).Font.Color = RGB(148, 163, 184)
            outR = outR + 1
        End If
    Next r

    wsSlp.Columns(1).ColumnWidth = 14: wsSlp.Columns(2).ColumnWidth = 30: wsSlp.Columns(3).ColumnWidth = 16
    wsSlp.Columns(4).ColumnWidth = 14: wsSlp.Columns(5).ColumnWidth = 14
    With wsSlp.PageSetup
        .Orientation = xlPortrait: .PaperSize = xlPaperA4: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 0
        .PrintArea = "$A$3:$E$" & outR
    End With
    wsSlp.Rows(1).RowHeight = 64
    wsSlp.Activate
    Call EndFastVbaV18(prevCalc)
    Call Render_Print_Toolbar_Row2_V18(wsSlp, "Print Slips|MACRO:Preview_Active_Print_Sheet_V18|T;Export PDF|MACRO:Export_Active_Sheet_PDF_V18|G;Rule 55 Challan|MACRO:Print_Delivery_Challan_V18|B;A5 Challan|MACRO:Print_A5_Gate_Challan_V18|BL;Bay Seq LIFO|MACRO:Build_Loading_Sequence_Manifest_V18|I")
    Call SyncActiveSheetAppShellV18(True)
    Exit Sub
ErrSlp:
    Call EndFastVbaV18(prevCalc): MsgBox "Party Slips error: " & Err.Description, vbExclamation
End Sub
`;

const V18_TOOLS_PARITY_MOD8 = `
'====================================================================
' GAADIDISPATCH V18 - MODULE 8: FULL APP PARITY TOOLS & UTILITIES
'====================================================================

' 34. QUICK SEARCH ANYWHERE [Ctrl+K] (DR / Party / AG / SO / Gaadi / OBD / SKU)
Public Sub Quick_Search_Anywhere_V18()
    Dim wb As Workbook, wsClean As Worksheet, wsArch As Worksheet, wsSrch As Worksheet, wsIn As Worksheet
    Dim q As String, canF As Boolean, lastR As Long, r As Long, outR As Long, prevCalc As Long
    Dim rowStr As String, drHit As String, firstDr As String

    Set wb = ThisWorkbook
    q = UCase(Trim(SafeInputBoxV18("Global Quick Search [Ctrl+K]:" & vbCrLf & "Koi bhi Gaadi No, DR Code, Agency No, Party Name, Sales Order, OBD, ya SKU likhein:", "Quick Search Anywhere [Ctrl+K]", "", canF)))
    If canF Or q = "" Then Exit Sub

    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrSrch
    Set wsSrch = GetOrCreateCleanSheetV16(wb, "Search_Results")
    wsSrch.Rows(1).RowHeight = 64
    wsSrch.Range("A2").Value = "QUICK SEARCH RESULTS: " & q
    wsSrch.Range("A2:H2").Merge
    wsSrch.Range("A2").Interior.Color = RGB(15, 23, 42): wsSrch.Range("A2").Font.Bold = True: wsSrch.Range("A2").Font.Color = RGB(255, 255, 255)
    wsSrch.Range("A3:H3").Value = Array("Source", "Demand ID / Ref", "Vehicle / Route", "DR / AG", "Party Name", "Sales Order", "Material / SKU", "Qty / Status")
    With wsSrch.Range("A3:H3"): .Interior.Color = RGB(30, 41, 59): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Borders.LineStyle = xlContinuous: End With

    outR = 3
    If SheetExistsV16(wb, "Demand_Archive") Then
        Set wsArch = wb.Worksheets("Demand_Archive")
        lastR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastR
            rowStr = UCase(CStr(wsArch.Cells(r, 1).Value) & " " & CStr(wsArch.Cells(r, 3).Value) & " " & CStr(wsArch.Cells(r, 5).Value) & " " & CStr(wsArch.Cells(r, 6).Value) & " " & CStr(wsArch.Cells(r, 7).Value) & " " & CStr(wsArch.Cells(r, 8).Value) & " " & CStr(wsArch.Cells(r, 9).Value) & " " & CStr(wsArch.Cells(r, 13).Value))
            If InStr(1, rowStr, q) > 0 Then
                outR = outR + 1
                wsSrch.Cells(outR, 1).Value = "ARCHIVE": wsSrch.Cells(outR, 2).Value = wsArch.Cells(r, 1).Value
                wsSrch.Cells(outR, 3).Value = wsArch.Cells(r, 3).Value & " (" & wsArch.Cells(r, 4).Value & ")"
                wsSrch.Cells(outR, 4).Value = wsArch.Cells(r, 6).Value & " / AG:" & wsArch.Cells(r, 5).Value
                wsSrch.Cells(outR, 5).Value = wsArch.Cells(r, 8).Value: wsSrch.Cells(outR, 6).Value = wsArch.Cells(r, 7).Value
                wsSrch.Cells(outR, 7).Value = wsArch.Cells(r, 9).Value & " " & wsArch.Cells(r, 10).Value
                wsSrch.Cells(outR, 8).Value = wsArch.Cells(r, 11).Value & " [" & wsArch.Cells(r, 12).Value & "]"
                wsSrch.Range(wsSrch.Cells(outR, 1), wsSrch.Cells(outR, 8)).Interior.Color = RGB(238, 242, 255)
                If outR >= 250 Then Exit For
            End If
        Next r
    End If

    If SheetExistsV16(wb, "Cleaned_Data") And outR < 250 Then
        Set wsClean = wb.Worksheets("Cleaned_Data")
        Dim cSO As Long, cDR As Long, cPt As Long, cRt As Long, cAg As Long, cSk As Long, cDs As Long, cOp As Long
        cSO = FindColV16(wsClean, "Sales Order", 4): cDR = FindColV16(wsClean, "Sold-to Party", 18)
        cPt = FindColV16(wsClean, "Sold to Party Name", 19): cRt = FindColV16(wsClean, "Route", 20)
        cAg = FindColV16(wsClean, "Agency", 21): cSk = FindColV16(wsClean, "Product", 32)
        cDs = FindColV16(wsClean, "Product Description", 33): cOp = FindColV16(wsClean, "Open Quantity", 62)
        lastR = wsClean.Cells(wsClean.Rows.Count, cOp).End(xlUp).Row
        For r = 2 To lastR
            If Val(wsClean.Cells(r, cOp).Value) > 0 Then
                drHit = ResolveCleanCellDrV17(wsClean, r, cDR, FindPosOrAAColV17(wsClean), wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column)
                rowStr = UCase(drHit & " " & CStr(wsClean.Cells(r, cAg).Value) & " " & CStr(wsClean.Cells(r, cSO).Value) & " " & CStr(wsClean.Cells(r, cPt).Value) & " " & CStr(wsClean.Cells(r, cRt).Value) & " " & CStr(wsClean.Cells(r, cSk).Value))
                If InStr(1, rowStr, q) > 0 Then
                    outR = outR + 1: If firstDr = "" Then firstDr = drHit
                    wsSrch.Cells(outR, 1).Value = "PENDING": wsSrch.Cells(outR, 2).Value = "Row " & r
                    wsSrch.Cells(outR, 3).Value = wsClean.Cells(r, cRt).Value: wsSrch.Cells(outR, 4).Value = drHit & " / " & wsClean.Cells(r, cAg).Value
                    wsSrch.Cells(outR, 5).Value = wsClean.Cells(r, cPt).Value: wsSrch.Cells(outR, 6).Value = wsClean.Cells(r, cSO).Value
                    wsSrch.Cells(outR, 7).Value = wsClean.Cells(r, cSk).Value & " " & wsClean.Cells(r, cDs).Value
                    wsSrch.Cells(outR, 8).Value = wsClean.Cells(r, cOp).Value & " Bags (Open)"
                    wsSrch.Range(wsSrch.Cells(outR, 1), wsSrch.Cells(outR, 8)).Interior.Color = RGB(236, 253, 245)
                    If outR >= 250 Then Exit For
                End If
            End If
        Next r
    End If

    If outR > 3 Then wsSrch.Range("A4:H" & outR).Borders.LineStyle = xlContinuous
    Call FastSheetLayoutAndPrintV18(wsSrch, "Search_Results", 0, 18)
    wsSrch.Rows(1).RowHeight = 64
    wsSrch.PageSetup.PrintArea = "$A$2:$H$" & Application.Max(4, outR)
    wsSrch.Activate
    Call EndFastVbaV18(prevCalc)
    Call SyncActiveSheetAppShellV18(True)
    If firstDr <> "" Then
        If MsgBox((outR - 3) & " match mile! First match (" & firstDr & ") ko Quick_Input F14 me append karein?", vbYesNo + vbQuestion, "Search Results") = vbYes Then
            Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input")
            wsIn.Range("F14").Value = Trim(CStr(wsIn.Range("F14").Value) & " " & firstDr)
            wsIn.Activate
            Call Refresh_PreDemand_Matrix_Preview
        End If
    Else
        MsgBox "Total " & (outR - 3) & " matching records Search_Results sheet par dikhaye gaye hain.", vbInformation, "Quick Search [Ctrl+K]"
    End If
    Exit Sub
ErrSrch:
    Call EndFastVbaV18(prevCalc)
    MsgBox "Search error: " & Err.Description, vbExclamation, "Error"
End Sub

' 35. QUICK INPUT POPUP WINDOW [F4]
Public Sub Open_Quick_Popup_Window_V18()
    Dim wb As Workbook, wsIn As Worksheet, vStr As String, pStr As String, rStr As String, canF As Boolean
    Set wb = ThisWorkbook: Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input")

    vStr = UCase(Trim(SafeInputBoxV18("Quick Popup Step 1/3 - Gaadi No likhein (ya Gate Hold ke liye H likhein):", "Quick Input Popup [F4]", CStr(wsIn.Range("F13").Value), canF)))
    If canF Or vStr = "" Then Exit Sub
    If vStr = "H" Or vStr = "HOLD" Then
        wsIn.Range("F25").Value = vStr & " "
        Call Pick_Vehicle_Or_Gate_Hold_V18
        vStr = UCase(Trim(CStr(wsIn.Range("F13").Value)))
    End If
    pStr = Trim(SafeInputBoxV18("Quick Popup Step 2/3 - Parties / Agency / DR Sequence (space se alag):", "Quick Input Popup [F4]", CStr(wsIn.Range("F14").Value), canF))
    If canF Or pStr = "" Then Exit Sub
    rStr = Trim(SafeInputBoxV18("Quick Popup Step 3/3 - Route Filter (Optional, blank chhodein for All):", "Quick Input Popup [F4]", CStr(wsIn.Range("F15").Value), canF))
    If canF Then Exit Sub

    wsIn.Range("F13").Value = vStr: wsIn.Range("F14").Value = pStr: wsIn.Range("F15").Value = rStr
    Call Refresh_PreDemand_Matrix_Preview
    If MsgBox("Popup Preview Ready!" & vbCrLf & "Gaadi: " & vStr & vbCrLf & "Parties: " & pStr & vbCrLf & vbCrLf & "Abhi Demand Generate karein?", vbYesNo + vbQuestion, "Confirm Generate [F4]") = vbYes Then
        Call Run_Demand_In_Typed_Sequence
    End If
End Sub

' 36. WHATSAPP MESSAGE PARSER [Alt+W]
Public Sub Paste_WhatsApp_To_QuickInput_V18()
    Dim wsIn As Worksheet, rawMsg As String, canF As Boolean, toks As Variant, t As Variant
    Dim tok As String, vehFound As String, partySeq As String, c As String, cleanT As String
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    rawMsg = SafeInputBoxV18("WhatsApp Dispatch Message yahan paste karein:" & vbCrLf & "(e.g. 'PB07AS3218 ag 81 82 POS1717')", "WhatsApp Msg Parser [Alt+W]", "", canF)
    If canF Or Trim(rawMsg) = "" Then Exit Sub

    cleanT = Replace(Replace(Replace(Replace(Replace(rawMsg, vbCrLf, " "), vbLf, " "), ",", " "), ";", " "), ":", " ")
    toks = Split(UCase(cleanT), " ")
    For Each t In toks
        tok = Trim(CStr(t))
        If tok <> "" And tok <> "AG" And tok <> "DR" And tok <> "GAADI" And tok <> "TRUCK" And tok <> "NO" Then
            If Len(tok) >= 8 And Left(tok, 2) Like "[A-Z][A-Z]" And Right(tok, 4) Like "####" Then
                vehFound = tok
            ElseIf Left(tok, 2) = "DR" Or Left(tok, 3) = "POS" Or Left(tok, 4) = "HOLD" Or IsNumeric(tok) Then
                partySeq = Trim(partySeq & " " & tok)
            End If
        End If
    Next t

    If vehFound <> "" Then wsIn.Range("F13").Value = vehFound
    If partySeq <> "" Then wsIn.Range("F14").Value = partySeq
    Call Refresh_PreDemand_Matrix_Preview
    MsgBox "WhatsApp Parsed!" & vbCrLf & "Gaadi: " & IIf(vehFound = "", "(Not detected)", vehFound) & vbCrLf & "Parties: " & IIf(partySeq = "", "(None)", partySeq), vbInformation, "WhatsApp Import"
End Sub

' 37. BULK 40-50 TRUCKS BATCH PAD
Public Sub Bulk_Multi_Truck_Batch_V18()
    Dim wb As Workbook, wsPad As Worksheet, wsIn As Worksheet, lastR As Long, r As Long
    Dim vNo As String, pSeq As String, rtVal As String, dtVal As String, doneCnt As Long, prevCalc As Long
    Set wb = ThisWorkbook: Set wsIn = GetOrCreateSheetV16(wb, "Quick_Input")

    If Not SheetExistsV16(wb, "Bulk_Input_Pad") Then
        Set wsPad = GetOrCreateCleanSheetV16(wb, "Bulk_Input_Pad")
        wsPad.Rows(1).RowHeight = 64
        wsPad.Range("A2:E2").Value = Array("Vehicle / Gaadi No", "Parties / DR / AG Sequence", "Route Filter (Opt)", "Channel (STANDARD/POS)", "Demand Date (Opt dd.mm.yyyy)")
        With wsPad.Range("A2:E2"): .Interior.Color = RGB(67, 56, 202): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
        wsPad.Range("A3:E3").Value = Array("PB07AS3218", "81 82", "", "STANDARD", "")
        Call FastSheetLayoutAndPrintV18(wsPad, "Bulk_Input_Pad", 0, 20)
        wsPad.Rows(1).RowHeight = 64
        wsPad.PageSetup.PrintArea = "$A$2:$E$50"
        wsPad.Activate
        Call SyncActiveSheetAppShellV18(True)
        MsgBox "'Bulk_Input_Pad' sheet ban gayi hai! Row 3+ me Col A me 40-50 Gaadi Nos aur Col B me Parties/DR paste karke dubara 'Bulk 40-50 Trucks' dabayein.", vbInformation, "Bulk Truck Pad Ready"
        Exit Sub
    End If

    Set wsPad = wb.Worksheets("Bulk_Input_Pad")
    lastR = wsPad.Cells(wsPad.Rows.Count, 1).End(xlUp).Row
    If lastR < 3 Or ActiveSheet.Name <> "Bulk_Input_Pad" Then
        wsPad.Activate
        Call SyncActiveSheetAppShellV18(True)
        If MsgBox("'Bulk_Input_Pad' me " & Application.Max(0, lastR - 2) & " trucks dikh rahe hain. Kya sabhi ko batch-generate karein?", vbYesNo + vbQuestion, "Run Bulk Batch") <> vbYes Then Exit Sub
    End If

    wsIn.Range("A31").Value = "STAY_DRAFT"
    For r = 3 To lastR
        vNo = UCase(Trim(CStr(wsPad.Cells(r, 1).Value)))
        pSeq = Trim(CStr(wsPad.Cells(r, 2).Value))
        rtVal = Trim(CStr(wsPad.Cells(r, 3).Value))
        dtVal = Trim(CStr(wsPad.Cells(r, 5).Value))
        If vNo <> "" And pSeq <> "" Then
            wsIn.Range("F13").Value = vNo: wsIn.Range("F14").Value = pSeq
            wsIn.Range("F15").Value = rtVal: wsIn.Range("F26").Value = dtVal
            Application.DisplayAlerts = False
            Call Run_Demand_In_Typed_Sequence
            Application.DisplayAlerts = True
            doneCnt = doneCnt + 1
        End If
    Next r
    MsgBox doneCnt & " trucks batch-generate ho kar Demand_Archive & sabhi sheets me sync ho gayi hain!", vbInformation, "Bulk Batch Complete"
End Sub

' 38. SKIPPED OPEN ORDERS FINDER (UNPLANNED)
Public Sub Find_Skipped_Open_Orders_V18()
    Dim wb As Workbook, wsClean As Worksheet, wsArch As Worksheet, wsSkp As Worksheet
    Dim dictPlan As Object, colSO As Long, colDR As Long, colPt As Long, colRt As Long, colSk As Long, colOp As Long, colAA As Long
    Dim lastC As Long, lastCol As Long, r As Long, outR As Long, prevCalc As Long
    Dim drV As String, soV As String, skV As String, opQ As Double, alQ As Double, avQ As Double, k As String

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Cleaned_Data") Then MsgBox "Cleaned_Data khali hai.", vbExclamation: Exit Sub
    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrSkp
    Set wsClean = wb.Worksheets("Cleaned_Data"): Set wsArch = EnsureArchiveSheetV16(wb)
    Set dictPlan = BuildPlannedQtyMapV16(wsArch)
    Set wsSkp = GetOrCreateCleanSheetV16(wb, "Skipped_Open_Orders")
    wsSkp.Rows(1).RowHeight = 64
    wsSkp.Range("A2:G2").Merge: wsSkp.Range("A2").Value = "UNPLANNED / SKIPPED OPEN ORDERS"
    With wsSkp.Range("A2:G2"): .Interior.Color = RGB(154, 52, 18): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
    wsSkp.Range("A3:G3").Value = Array("SR", "Route", "DR / POS Code", "Party Name", "Sales Order", "Material Code", "Unplanned Open Bags")
    With wsSkp.Range("A3:G3"): .Interior.Color = RGB(30, 41, 59): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With

    colSO = FindColV16(wsClean, "Sales Order", 4): colDR = FindColV16(wsClean, "Sold-to Party", 18)
    colPt = FindColV16(wsClean, "Sold to Party Name", 19): colRt = FindColV16(wsClean, "Route", 20)
    colSk = FindColV16(wsClean, "Product", 32): colOp = FindColV16(wsClean, "Open Quantity", 62): colAA = FindPosOrAAColV17(wsClean)
    lastC = wsClean.Cells(wsClean.Rows.Count, colOp).End(xlUp).Row: lastCol = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column
    outR = 3
    For r = 2 To lastC
        opQ = Val(wsClean.Cells(r, colOp).Value)
        If opQ > 0 Then
            drV = ResolveCleanCellDrV17(wsClean, r, colDR, colAA, lastCol)
            soV = UCase(CleanImportTokenV17(wsClean.Cells(r, colSO).Value))
            skV = UCase(CleanImportTokenV17(wsClean.Cells(r, colSk).Value))
            k = drV & "||" & soV & "||" & skV
            alQ = IIf(dictPlan.Exists(k), Val(dictPlan(k)), 0#): avQ = Application.Max(0, opQ - alQ)
            If avQ > 0 Then
                outR = outR + 1
                wsSkp.Cells(outR, 1).Value = outR - 3: wsSkp.Cells(outR, 2).Value = wsClean.Cells(r, colRt).Value
                wsSkp.Cells(outR, 3).Value = drV: wsSkp.Cells(outR, 4).Value = ResolveCleanCellPartyV17(wsClean, r, colPt, lastCol)
                wsSkp.Cells(outR, 5).Value = soV: wsSkp.Cells(outR, 6).Value = skV: wsSkp.Cells(outR, 7).Value = avQ
            End If
        End If
    Next r
    If outR >= 4 Then wsSkp.Range("A4:G" & outR).Borders.LineStyle = xlContinuous
    Call FastSheetLayoutAndPrintV18(wsSkp, "Skipped_Open_Orders", 0, 18)
    wsSkp.Rows(1).RowHeight = 64
    wsSkp.PageSetup.PrintArea = "$A$2:$G$" & Application.Max(4, outR)
    wsSkp.Activate
    Call EndFastVbaV18(prevCalc)
    Call SyncActiveSheetAppShellV18(True)
    MsgBox (outR - 3) & " unplanned / skipped open order lines 'Skipped_Open_Orders' sheet par dikhai gayi hain!", vbInformation, "Skipped Orders"
    Exit Sub
ErrSkp:
    Call EndFastVbaV18(prevCalc): MsgBox "Skipped error: " & Err.Description, vbExclamation
End Sub

' 39. DRAFT SLOTS 1/2/3 & WORKSPACE DATE SHIFTING
Public Sub Switch_Draft_Slot_V18(ByVal targetSlot As Long)
    Dim wsIn As Worksheet, curSlot As Long, curRow As Long, tgtRow As Long, c As Long
    If targetSlot < 1 Or targetSlot > 3 Then Exit Sub
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    curSlot = CLng(Val(wsIn.Range("A35").Value)): If curSlot < 1 Or curSlot > 3 Then curSlot = 1
    curRow = 35 + curSlot: tgtRow = 35 + targetSlot

    wsIn.Cells(curRow, 1).Value = wsIn.Range("F13").Value: wsIn.Cells(curRow, 2).Value = wsIn.Range("F14").Value
    wsIn.Cells(curRow, 3).Value = wsIn.Range("F15").Value: wsIn.Cells(curRow, 4).Value = wsIn.Range("F16").Value
    wsIn.Cells(curRow, 5).Value = wsIn.Range("F17").Value: wsIn.Cells(curRow, 6).Value = wsIn.Range("F25").Value
    wsIn.Cells(curRow, 7).Value = wsIn.Range("F26").Value
    wsIn.Range(wsIn.Cells(curRow, 1), wsIn.Cells(curRow, 7)).Font.Color = RGB(15, 23, 42)

    wsIn.Range("F13").Value = CStr(wsIn.Cells(tgtRow, 1).Value): wsIn.Range("F14").Value = CStr(wsIn.Cells(tgtRow, 2).Value)
    wsIn.Range("F15").Value = CStr(wsIn.Cells(tgtRow, 3).Value)
    wsIn.Range("F16").Value = IIf(Trim(CStr(wsIn.Cells(tgtRow, 4).Value)) = "", "STANDARD", CStr(wsIn.Cells(tgtRow, 4).Value))
    wsIn.Range("F17").Value = CStr(wsIn.Cells(tgtRow, 5).Value): wsIn.Range("F25").Value = CStr(wsIn.Cells(tgtRow, 6).Value)
    wsIn.Range("F26").Value = CStr(wsIn.Cells(tgtRow, 7).Value)
    wsIn.Range("A35").Value = targetSlot

    Call Render_Ditto_DateBar_V18(wsIn)
    If Trim(CStr(wsIn.Range("F14").Value)) <> "" Then Call Refresh_PreDemand_Matrix_Preview
End Sub

Public Sub Shift_Workspace_Date_V18(ByVal cmd As String)
    Dim wsIn As Worksheet, curTxt As String, baseDt As Date, p As Variant, canF As Boolean, inp As String
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    curTxt = Trim(CStr(wsIn.Range("F26").Value))
    baseDt = Date
    If curTxt <> "" Then
        p = Split(Replace(Replace(curTxt, "-", "."), "/", "."), ".")
        If UBound(p) = 2 And IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2)) Then baseDt = DateSerial(CLng(p(2)), CLng(p(1)), CLng(p(0)))
    End If

    Select Case UCase(Trim(cmd))
        Case "PREV": wsIn.Range("F26").Value = Format(baseDt - 1, "dd.mm.yyyy")
        Case "NEXT": wsIn.Range("F26").Value = Format(baseDt + 1, "dd.mm.yyyy")
        Case "TODAY": wsIn.Range("F26").Value = ""
        Case "PICK"
            inp = Trim(SafeInputBoxV18("Planning / Demand Date enter karein (dd.mm.yyyy) ya blank chhodein for Today:", "Date Workspace", Format(baseDt, "dd.mm.yyyy"), canF))
            If canF Then Exit Sub
            wsIn.Range("F26").Value = inp
    End Select
    Call Render_Ditto_DateBar_V18(wsIn)
End Sub

' 40. DAILY AUDIT & HEALTH CHECK + PRINT STUDIO + LOADING SEQUENCE (LIFO) + OPERATIONAL SHEETS
Public Sub Run_Daily_Audit_Health_Check_V18()
    Dim wb As Workbook, wsArch As Worksheet, wsAud As Worksheet, r As Long, lastR As Long, outR As Long, prevCalc As Long
    Dim unpunchedCnt As Long, zeroVehCnt As Long
    Set wb = ThisWorkbook
    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrAud
    Set wsAud = GetOrCreateCleanSheetV16(wb, "Daily_Audit_Report")
    wsAud.Rows(1).RowHeight = 64
    wsAud.Range("A2:E2").Merge: wsAud.Range("A2").Value = "DAILY ADMIN AUDIT & SYSTEM HEALTH CHECK"
    wsAud.Range("A2").Interior.Color = RGB(88, 28, 135): wsAud.Range("A2").Font.Bold = True: wsAud.Range("A2").Font.Color = RGB(255, 255, 255)
    wsAud.Range("A3:E3").Value = Array("Check Type", "Demand ID", "Vehicle No", "Party / SKU", "Audit Observation")
    With wsAud.Range("A3:E3"): .Interior.Color = RGB(30, 41, 59): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With

    outR = 3: unpunchedCnt = 0: zeroVehCnt = 0
    If SheetExistsV16(wb, "Demand_Archive") Then
        Set wsArch = wb.Worksheets("Demand_Archive"): lastR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastR
            If Trim(CStr(wsArch.Cells(r, 1).Value)) <> "" Then
                If Trim(CStr(wsArch.Cells(r, 13).Value)) = "" And InStr(1, UCase(CStr(wsArch.Cells(r, 12).Value)), "PUNCH") = 0 Then
                    unpunchedCnt = unpunchedCnt + 1: outR = outR + 1
                    wsAud.Range(wsAud.Cells(outR, 1), wsAud.Cells(outR, 5)).Value = Array("OBD UN-PUNCHED", wsArch.Cells(r, 1).Value, wsArch.Cells(r, 3).Value, wsArch.Cells(r, 8).Value & " / " & wsArch.Cells(r, 9).Value, "SAP OBD abhi punch nahi hua (" & wsArch.Cells(r, 11).Value & " bags)")
                End If
                If Left(UCase(Trim(CStr(wsArch.Cells(r, 3).Value))), 5) = "HOLD-" Then
                    zeroVehCnt = zeroVehCnt + 1: outR = outR + 1
                    wsAud.Range(wsAud.Cells(outR, 1), wsAud.Cells(outR, 5)).Value = Array("GATE HOLD TRUCK", wsArch.Cells(r, 1).Value, wsArch.Cells(r, 3).Value, wsArch.Cells(r, 6).Value, "Truck number assign karna baki hai (15. Change Gaadi No se assign karein)")
                End If
            End If
        Next r
    End If
    If outR = 3 Then
        outR = 4: wsAud.Range("A4:E4").Value = Array("ALL OK", "-", "-", "-", "0 Audit Issues — Sabhi demands cleanly punched & verified hain!")
    Else
        wsAud.Range("A4:E" & outR).Borders.LineStyle = xlContinuous
    End If
    Call FastSheetLayoutAndPrintV18(wsAud, "Daily_Audit_Report", 0, 18)
    wsAud.Rows(1).RowHeight = 64
    wsAud.PageSetup.PrintArea = "$A$2:$E$" & outR
    wsAud.Activate
    Call EndFastVbaV18(prevCalc)
    Call SyncActiveSheetAppShellV18(True)
    MsgBox "Health Audit Complete! Un-Punched OBD lines: " & unpunchedCnt & " | Gate HOLD lines: " & zeroVehCnt, vbInformation, "Admin & Health Check"
    Exit Sub
ErrAud:
    Call EndFastVbaV18(prevCalc): MsgBox "Audit error: " & Err.Description, vbExclamation
End Sub



Public Sub Run_EOD_Closing_Wizard_V18()
    Call Build_Pending_Summary_And_Prod_Plan
    Call Build_Freight_And_MIS_Report
    Call Backup_Demand_Archive
    MsgBox "EOD Closing Wizard Complete!" & vbCrLf & "1. Pending & Prod Plan updated." & vbCrLf & "2. Freight & MIS Executive Summary updated." & vbCrLf & "3. Timestamped Archive Backup sheet created.", vbInformation, "EOD Closing Wizard"
End Sub

Public Sub Peek_Date_Backup_Workspace_V18()
    Dim wb As Workbook, ws As Worksheet, listTxt As String, pick As String, canF As Boolean, cnt As Long
    Set wb = ThisWorkbook
    For Each ws In wb.Worksheets
        If InStr(1, UCase(ws.Name), "BACKUP") > 0 Then
            cnt = cnt + 1: listTxt = listTxt & cnt & ". " & ws.Name & vbCrLf
        End If
    Next ws
    If cnt = 0 Then
        If MsgBox("Abhi koi Backup_* sheet nahi hai. Kya abhi current Demand_Archive ka Backup banayein?", vbYesNo + vbQuestion, "Archive Backups") = vbYes Then Call Backup_Demand_Archive
        Exit Sub
    End If
    pick = Trim(SafeInputBoxV18("Available Backup Sheets:" & vbCrLf & listTxt & vbCrLf & "Open karne ke liye sheet ka naam likhein (ya NEW likh kar fresh backup banayein):", "Peek Date / Archive Backup", "", canF))
    If canF Or pick = "" Then Exit Sub
    If UCase(pick) = "NEW" Then
        Call Backup_Demand_Archive
    ElseIf SheetExistsV16(wb, pick) Then
        wb.Worksheets(pick).Activate
    Else
        MsgBox "Sheet '" & pick & "' nahi mili.", vbExclamation
    End If
End Sub

Public Sub Build_Operational_Ditto_Sheets_V18(ByVal sheetKey As String)
    Dim wb As Workbook, wsArch As Worksheet, wsTgt As Worksheet, lastR As Long, r As Long, outR As Long, prevCalc As Long
    If UCase(Trim(sheetKey)) = "LOADING_SEQUENCE" Then
        Call Build_Loading_Sequence_Manifest_V18
        Exit Sub
    End If
    Set wb = ThisWorkbook: Set wsArch = EnsureArchiveSheetV16(wb)
    Call BeginFastVbaV18(prevCalc)
    On Error GoTo ErrOp

    Select Case UCase(Trim(sheetKey))
        Case "LOADING_FLOOR_GUARD"
            Set wsTgt = GetOrCreateCleanSheetV16(wb, "Loading_Floor_Guard")
            wsTgt.Rows(1).RowHeight = 64
            wsTgt.Range("A2:H2").Merge: wsTgt.Range("A2").Value = "LOADING FLOOR KANTA GUARD & TOKEN REGISTER"
            With wsTgt.Range("A2:H2"): .Interior.Color = RGB(15, 23, 42): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            wsTgt.Range("A3:H3").Value = Array("SR", "Demand ID", "Vehicle No", "Party Name", "Material", "Bags", "Bay / Guard Check", "Loading Status")
            With wsTgt.Range("A3:H3"): .Interior.Color = RGB(6, 95, 70): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            lastR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row: outR = 3
            For r = 2 To lastR
                If Trim(CStr(wsArch.Cells(r, 1).Value)) <> "" Then
                    outR = outR + 1
                    wsTgt.Range(wsTgt.Cells(outR, 1), wsTgt.Cells(outR, 8)).Value = Array(outR - 3, wsArch.Cells(r, 1).Value, wsArch.Cells(r, 3).Value, wsArch.Cells(r, 8).Value, wsArch.Cells(r, 10).Value, wsArch.Cells(r, 11).Value, "[  ] Token OK", wsArch.Cells(r, 12).Value)
                End If
            Next r
            If outR >= 4 Then wsTgt.Range("A4:H" & outR).Borders.LineStyle = xlContinuous
            wsTgt.PageSetup.PrintArea = "$A$2:$H$" & Application.Max(4, outR)
        Case "OPS_RADAR_REPORTS"
            Set wsTgt = GetOrCreateCleanSheetV16(wb, "Ops_Radar_Reports")
            wsTgt.Rows(1).RowHeight = 64
            wsTgt.Range("A2:C2").Merge: wsTgt.Range("A2").Value = "OPERATIONS RADAR & EXECUTIVE KPI BOARD"
            With wsTgt.Range("A2:C2"): .Interior.Color = RGB(15, 23, 42): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            wsTgt.Range("A3:C3").Value = Array("Operations KPI Metric", "Live Value", "Target / Note")
            With wsTgt.Range("A3:C3"): .Interior.Color = RGB(30, 41, 59): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            wsTgt.Range("A4:C4").Value = Array("SAP Pending Open Bags", "=Quick_Input!G3", "Cleaned_Data live sum")
            wsTgt.Range("A5:C5").Value = Array("Total Planned Dispatch Bags", "=Quick_Input!I3", "Demand_Archive live sum")
            wsTgt.Range("A6:C6").Value = Array("Remaining Unplanned Balance", "=Quick_Input!J3", "Actionable open qty")
            wsTgt.Range("A7:C7").Value = Array("Ready FG Stock Bags", "=Quick_Input!M3", "FG_Stock_Master")
            wsTgt.Range("A8:C8").Value = Array("Net Production Gap", "=Quick_Input!O3", "Order_Production_Plan")
            wsTgt.Range("A4:C8").Borders.LineStyle = xlContinuous
            wsTgt.PageSetup.PrintArea = "$A$2:$C$8"
        Case "MASTER_SHEET"
            Set wsTgt = GetOrCreateCleanSheetV16(wb, "Master_Sheet")
            wsTgt.Rows(1).RowHeight = 64
            wsTgt.Range("A2:C2").Merge: wsTgt.Range("A2").Value = "MASTER DIRECTORY (VEHICLE / DR / FG)"
            With wsTgt.Range("A2:C2"): .Interior.Color = RGB(30, 41, 59): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            wsTgt.Range("A3:C3").Value = Array("Master Directory", "Records Count", "Sheet Action")
            With wsTgt.Range("A3:C3"): .Interior.Color = RGB(51, 65, 85): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            wsTgt.Range("A4:C4").Value = Array("Vehicle & Transporter Master", "=IFERROR(MAX(0,COUNTA(Vehicle_Master!B:B)-2),0)", "Sheet: Vehicle_Master")
            wsTgt.Range("A5:C5").Value = Array("DR / Agency / Route Master", "=IFERROR(MAX(0,COUNTA(DR_Agency_Route_Master!B:B)-2),0)", "Sheet: DR_Agency_Route_Master")
            wsTgt.Range("A6:C6").Value = Array("FG Stock Master (MB52)", "=IFERROR(MAX(0,COUNTA(FG_Stock_Master!A:A)-1),0)", "Sheet: FG_Stock_Master")
            wsTgt.Range("A4:C6").Borders.LineStyle = xlContinuous
            wsTgt.PageSetup.PrintArea = "$A$2:$C$6"
        Case "SELF_BUILDER_STUDIO"
            Set wsTgt = GetOrCreateCleanSheetV16(wb, "Self_Builder_Studio")
            wsTgt.Rows(1).RowHeight = 64
            wsTgt.Range("A2:C2").Merge: wsTgt.Range("A2").Value = "SELF-BUILDER & CUSTOM FORMULA STUDIO"
            With wsTgt.Range("A2:C2"): .Interior.Color = RGB(67, 56, 202): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            wsTgt.Range("A3:C3").Value = Array("Studio Setting / Formula", "Active Value", "Description")
            With wsTgt.Range("A3:C3"): .Interior.Color = RGB(49, 46, 129): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): End With
            wsTgt.Range("A4:C4").Value = Array("Bag Weight (Kg)", 50, "MT = Bags * Kg / 1000")
            wsTgt.Range("A5:C5").Value = Array("Standard Truck Capacity (Bags)", 360, "18 MT Truck")
            wsTgt.Range("A6:C6").Value = Array("Custom Formula Slot", "=Quick_Input!I3*50/1000", "Total Planned MT")
            wsTgt.Range("A4:C6").Borders.LineStyle = xlContinuous
            wsTgt.PageSetup.PrintArea = "$A$2:$C$6"
    End Select
    Call FastSheetLayoutAndPrintV18(wsTgt, sheetKey, 0, 18)
    wsTgt.Rows(1).RowHeight = 64
    wsTgt.Activate
    Call EndFastVbaV18(prevCalc)
    Call SyncActiveSheetAppShellV18(True)
    Exit Sub
ErrOp:
    Call EndFastVbaV18(prevCalc)
End Sub

Public Sub Setup_Freight_On_QuickInput_V18()
    Dim wsIn As Worksheet, rateStr As String, canF As Boolean
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    rateStr = Trim(SafeInputBoxV18("Active Gaadi (" & CStr(wsIn.Range("F13").Value) & ") ke liye Freight Rate / POS Code likhein (e.g. 12500 ya POS1717):", "Freight / POS Setup", CStr(wsIn.Range("F17").Value), canF))
    If canF Then Exit Sub
    wsIn.Range("F17").Value = rateStr
End Sub

Public Sub Cycle_Staff_Role_Preset_V18()
    Dim wsIn As Worksheet, cur As String, nxt As String
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    cur = UCase(Trim(CStr(wsIn.Range("A40").Value)))
    Select Case cur
        Case "FULL_ADMIN": nxt = "DISPATCH_PLANNER"
        Case "DISPATCH_PLANNER": nxt = "SAP_OPERATOR"
        Case "SAP_OPERATOR": nxt = "LOADING_SUPERVISOR"
        Case "LOADING_SUPERVISOR": nxt = "ACCOUNTS_FREIGHT"
        Case Else: nxt = "FULL_ADMIN"
    End Select
    wsIn.Range("A40").Value = nxt
    Call Render_Ditto_SidebarV18(wsIn, (UCase(Trim(CStr(wsIn.Range("A30").Value))) = "SAP"))
    MsgBox "Staff Role Preset switched to: " & nxt, vbInformation, "Role Preset"
End Sub

Public Function CheckSupervisorPinV18(ByVal actionName As String) As Boolean
    Dim wsIn As Worksheet, pinSaved As String, entered As String, canF As Boolean
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    pinSaved = Trim(CStr(wsIn.Range("A39").Value))
    If pinSaved = "" Then CheckSupervisorPinV18 = True: Exit Function
    entered = Trim(SafeInputBoxV18("Supervisor PIN required for '" & actionName & "':", "Supervisor PIN Guard", "", canF))
    If canF Or entered <> pinSaved Then
        MsgBox "Galat PIN ya Cancelled — action rok diya gaya.", vbExclamation, "PIN Guard"
        CheckSupervisorPinV18 = False
    Else
        CheckSupervisorPinV18 = True
    End If
End Function

Public Sub Manage_Supervisor_Pin_V18()
    Dim wsIn As Worksheet, curPin As String, newPin As String, canF As Boolean
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    curPin = Trim(CStr(wsIn.Range("A39").Value))
    If curPin <> "" Then
        If Not CheckSupervisorPinV18("Change/Disable PIN") Then Exit Sub
    End If
    newPin = Trim(SafeInputBoxV18("Naya 4-digit Supervisor PIN set karein (ya disable karne ke liye BLANK chhod kar OK dabayein):", "Supervisor PIN Guard", "", canF))
    If canF Then Exit Sub
    wsIn.Range("A39").Value = newPin
    MsgBox IIf(newPin = "", "Supervisor PIN Guard OFF kar diya gaya hai.", "Supervisor PIN Guard ON ho gaya hai!"), vbInformation, "PIN Guard"
End Sub

Public Sub Configure_Brand_Firm_Title_V18()
    Dim wsIn As Worksheet, nm As String, canF As Boolean
    Set wsIn = GetOrCreateSheetV16(ThisWorkbook, "Quick_Input")
    nm = Trim(SafeInputBoxV18("Company / Firm Title likhein (Sidebar aur Challan Print par dikhega):", "Brand & Firm Settings", CStr(wsIn.Range("A34").Value), canF))
    If canF Or nm = "" Then Exit Sub
    wsIn.Range("A34").Value = nm
    Call Render_Ditto_SidebarV18(wsIn, (UCase(Trim(CStr(wsIn.Range("A30").Value))) = "SAP"))
End Sub

Public Sub Select_Excel_Theme_Zoom_V18()
    Dim zStr As String, canF As Boolean, zVal As Long
    zStr = Trim(SafeInputBoxV18("Screen Zoom % enter karein (70 to 115, ya FIT likhein auto-fit ke liye):", "Themes & Size / Zoom", "88", canF))
    If canF Or zStr = "" Then Exit Sub
    If UCase(zStr) = "FIT" Then
        Call FitSheetForCurrentScreenV18(ActiveSheet, True)
    Else
        zVal = CLng(Val(zStr))
        If zVal >= 60 And zVal <= 140 Then ActiveWindow.Zoom = zVal
    End If
End Sub

Public Sub Save_Full_Workbook_Copy_V18()
    Dim p As String
    p = ThisWorkbook.Path & "\GaadiDispatch_Backup_" & Format(Now, "yyyymmdd_hhnn") & ".xlsm"
    On Error GoTo ErrSv
    ThisWorkbook.SaveCopyAs p
    MsgBox "Full .xlsm Workbook Backup save ho gaya:" & vbCrLf & p, vbInformation, "Export Workbook"
    Exit Sub
ErrSv:
    ThisWorkbook.Save
    MsgBox "Workbook saved!", vbInformation
End Sub

Public Sub Show_User_Guide_Complete_V18()
    Call Show_Shortcut_CheatSheet_V18
End Sub
`;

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

  // Append balanced V17/V18 addons across Mod1..Mod6 so every .bas module remains strictly under 64 KB
  mod2Sections.push(V17_OPS_MACROS_MOD2.trim());
  mod3Sections.push(V17_RENDER_HELPERS_MOD3.trim());
  mod3Sections.push(V18_OFFLINE_MASTER_MOD3.trim());
  mod4Sections.push(V17_AA_HELPERS_MOD4.trim());
  mod4Sections.push(V18_OFFLINE_SUITE_MOD4.trim());

  const mod1 = formatModuleBody({
    id: 'mod1',
    moduleName: 'GaadiDispatch_Mod1_Core',
    fileName: 'GaadiDispatch_Mod1_Core.bas',
    title: 'Module 1: Core & Demand Generation',
    subtitle: 'Setup_Demand_System (30+ buttons) + Macros 1-4 & 11 (Import, Generate, Save, Preview, Punch)',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V18 - MODULE 1 OF 6: CORE & DEMAND GENERATION",
      "' Macros: Setup_Demand_System, 1. Generate (incl. Col AA/POS + F26/A31), 2. Save, 3. Preview, 4. SAP Punch, 11. Import",
      "' Import all 6 modules (Mod1..Mod6), then run Setup_Demand_System (Alt+F8).",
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
      "' GAADIDISPATCH V18 - MODULE 2 OF 6: OPERATIONS & V17 POWER MACROS",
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
    title: 'Module 3: Renderers, Ribbon & Colour Engine',
    subtitle: 'Matrix, Merged/Individual & Row-Wise Builders, Excel Ribbon, Shortcuts & 287K Pastel Colour Engine',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V18 - MODULE 3 OF 6: RENDERERS, RIBBON & COLOUR ENGINE",
      "' Contains Matrix Renderers, Row-Wise Builder, Excel Ribbon, Grid Auto-Fit & 287K Pastel Colour Engine",
      "'====================================================================",
    ],
    sections: mod3Sections,
    includeAttributeHeader: includeAttr,
  });

  const mod4 = formatModuleBody({
    id: 'mod4',
    moduleName: 'GaadiDispatch_Mod4_Engine',
    fileName: 'GaadiDispatch_Mod4_Engine.bas',
    title: 'Module 4: Shared Engine, VL06O, Freight/MIS & Prod Plan',
    subtitle: 'Archive Sync, Fast Layout, Col AA / POS Matcher, VL06O Audit, Freight/MIS & Pending/Prod Plan',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V18 - MODULE 4 OF 6: SHARED ENGINE, VL06O AUDIT & MIS REPORTS",
      "' Contains Archive Utilities, Fast PageSetup Cache, VL06O Reco, Freight/MIS & Pending Prod Plan",
      "'====================================================================",
    ],
    sections: mod4Sections,
    includeAttributeHeader: includeAttr,
  });

  const mod5 = formatModuleBody({
    id: 'mod5',
    moduleName: 'GaadiDispatch_Mod5_Matrix',
    fileName: 'GaadiDispatch_Mod5_Matrix.bas',
    title: 'Module 5: Pre-Demand Matrix & 3-Mode App Shell',
    subtitle: 'Refresh_PreDemand_Matrix_Preview + 3-Mode Standalone UI (Standard / SAP Fiori / Excel) & T-Code [F9]',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V18 - MODULE 5 OF 6: PRE-DEMAND MATRIX & 3-MODE APP SHELL",
      "' Macros: Refresh_PreDemand_Matrix_Preview, Standard/SAP Fiori/Excel Views & T-Code Search",
      "'====================================================================",
    ],
    sections: [V18_MATRIX_PREVIEW_MOD5.trim()],
    includeAttributeHeader: includeAttr,
  });

  const mod6 = formatModuleBody({
    id: 'mod6',
    moduleName: 'GaadiDispatch_Mod6_AppParity',
    fileName: 'GaadiDispatch_Mod6_AppParity.bas',
    title: 'Module 6: Speed Engine, Cancel Safety & App Parity',
    subtitle: 'BeginFastVba, SafeInputBox, 1-Line Express [Ctrl+E], Agency Short Check, Party Finder, Truck/HOLD Picker & Route FG Plan',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V18 - MODULE 6 OF 6: SPEED ENGINE, CANCEL SAFETY & APP PARITY",
      "' Macros: Route FG Plan, Agency Short Check, 1-Line Express, Party Finder, Truck/HOLD Picker & Clone Demand",
      "'====================================================================",
    ],
    sections: [V18_APP_PARITY_MOD6.trim()],
    includeAttributeHeader: includeAttr,
  });

  const mod7 = formatModuleBody({
    id: 'mod7',
    moduleName: 'GaadiDispatch_Mod7_DittoShell',
    fileName: 'GaadiDispatch_Mod7_DittoShell.bas',
    title: 'Module 7: 100% Ditto Sidebar, 22-Sheet Tabs & Date Workspace',
    subtitle: 'Full Left Sidebar (Desk Switcher, 22 Sheets, 16 Utilities), Row-4 Date Bar, Draft 1/2/3 & Child Nav',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V18 - MODULE 7 OF 8: 100% WEB-APP DITTO SHELL",
      "' Renders Full Sidebar, 22-Tab Strip, Date Workspace Bar & Child Sheet Nav",
      "'====================================================================",
    ],
    sections: [V18_DITTO_SHELL_MOD7.trim()],
    includeAttributeHeader: includeAttr,
  });

  const mod8 = formatModuleBody({
    id: 'mod8',
    moduleName: 'GaadiDispatch_Mod8_Tools',
    fileName: 'GaadiDispatch_Mod8_Tools.bas',
    title: 'Module 8: App-Parity Tools, Search, WhatsApp, Bulk Pad & EOD',
    subtitle: 'Quick Search [Ctrl+K], F4 Popup, WhatsApp Parser [Alt+W], Bulk 50-Truck Pad, Skipped Finder, Audit, Challan Print, EOD & PIN',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V18 - MODULE 8 OF 8: APP PARITY TOOLS & UTILITIES",
      "' Ctrl+K Search, F4 Popup, WhatsApp, Bulk Pad, Audit, Challan, EOD & PIN",
      "'====================================================================",
    ],
    sections: [V18_TOOLS_PARITY_MOD8.trim()],
    includeAttributeHeader: includeAttr,
  });

  const suite: SplitVbaSuite = {
    mod1,
    mod2,
    mod3,
    mod4,
    mod5,
    mod6,
    mod7,
    mod8,
    modules: [mod1, mod2, mod3, mod4, mod5, mod6, mod7, mod8],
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

function buildWindowsXlsmAssemblerVbs(): string {
  const lines = [
    'On Error Resume Next',
    'Set fso = CreateObject("Scripting.FileSystemObject")',
    'baseDir = fso.GetParentFolderName(WScript.ScriptFullName)',
    'xlsxPath = baseDir & "\\GaadiDispatch_Workbook.xlsx"',
    'xlsmPath = baseDir & "\\GaadiDispatch_Offline_Software.xlsm"',
    'If fso.FileExists(xlsmPath) Then',
    '  Set xlApp = CreateObject("Excel.Application")',
    '  xlApp.Visible = True',
    '  xlApp.Workbooks.Open xlsmPath',
    '  WScript.Quit 0',
    'End If',
    'If Not fso.FileExists(xlsxPath) Then',
    '  MsgBox "GaadiDispatch_Workbook.xlsx nahi mili.", vbCritical, "GaadiDispatch Offline"',
    '  WScript.Quit 1',
    'End If',
    'Set xlApp = CreateObject("Excel.Application")',
    'If Err.Number <> 0 Then',
    '  MsgBox "Microsoft Excel is PC par install hona zaroori hai.", vbCritical, "Excel Not Found"',
    '  WScript.Quit 1',
    'End If',
    'xlApp.Visible = True',
    'xlApp.DisplayAlerts = False',
    'Set wb = xlApp.Workbooks.Open(xlsxPath)',
    'Err.Clear',
    'Set vbProj = wb.VBProject',
    'If Err.Number <> 0 Then',
    '  MsgBox "1-TIME SETTING REQUIRED IN EXCEL:" & vbCrLf & vbCrLf & "File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings -> Tick [Trust access to the VBA project object model]." & vbCrLf & vbCrLf & "Iske baad dubara LAUNCH_EXCEL_SOFTWARE.bat chalayein (ya Alt+F11 se 6 .bas files import karein).", vbExclamation, "Enable VBA Access Once"',
    '  WScript.Quit 1',
    'End If',
    'vbaDir = baseDir & "\\VBA_Modules"',
    'vbProj.VBComponents.Import vbaDir & "\\GaadiDispatch_Mod1_Core.bas"',
    'vbProj.VBComponents.Import vbaDir & "\\GaadiDispatch_Mod2_Ops_V17.bas"',
    'vbProj.VBComponents.Import vbaDir & "\\GaadiDispatch_Mod3_Render.bas"',
    'vbProj.VBComponents.Import vbaDir & "\\GaadiDispatch_Mod4_Engine.bas"',
    'vbProj.VBComponents.Import vbaDir & "\\GaadiDispatch_Mod5_Matrix.bas"',
    'vbProj.VBComponents.Import vbaDir & "\\GaadiDispatch_Mod6_AppParity.bas"',
    'vbProj.VBComponents.Import vbaDir & "\\GaadiDispatch_Mod7_DittoShell.bas"',
    'vbProj.VBComponents.Import vbaDir & "\\GaadiDispatch_Mod8_Tools.bas"',
    'Set twComp = vbProj.VBComponents("ThisWorkbook")',
    'If Not twComp Is Nothing Then',
    '  twFile = vbaDir & "\\ThisWorkbook_AppMode_Event.txt"',
    '  If fso.FileExists(twFile) Then',
    '    Set ts = fso.OpenTextFile(twFile, 1)',
    '    twCode = ts.ReadAll()',
    '    ts.Close',
    '    twComp.CodeModule.DeleteLines 1, twComp.CodeModule.CountOfLines',
    '    twComp.CodeModule.AddFromString twCode',
    '  End If',
    'End If',
    'For Each wsItem In wb.Worksheets',
    '  If wsItem.Name = "Demand_View" Then',
    '    Set evComp = vbProj.VBComponents(wsItem.CodeName)',
    '    If Not evComp Is Nothing Then',
    '      evFile = vbaDir & "\\Demand_View_AutoSave_Event.txt"',
    '      If fso.FileExists(evFile) Then',
    '        Set ts = fso.OpenTextFile(evFile, 1)',
    '        evCode = ts.ReadAll()',
    '        ts.Close',
    '        evComp.CodeModule.DeleteLines 1, evComp.CodeModule.CountOfLines',
    '        evComp.CodeModule.AddFromString evCode',
    '      End If',
    '    End If',
    '    Exit For',
    '  End If',
    'Next',
    'xlApp.Run "Setup_Demand_System"',
    'wb.SaveAs xlsmPath, 52',
    'xlApp.DisplayAlerts = True',
    'MsgBox "GaadiDispatch Offline App (.xlsm) 100% Ditto Copy (22 Sheets Sidebar + Date Bar + Drafts + Audit + Challan + EOD + 40+ Macros) taiyaar hai! T-Code: F9 | Search: Ctrl+K | Popup: F4 | Mode: F8", vbInformation, "Offline App Ready"',
  ];
  return lines.join('\r\n') + '\r\n';
}

function buildLaunchBatScript(): string {
  return [
    '@echo off',
    'title GaadiDispatch Offline Excel Software (.xlsm)',
    'cd /d "%~dp0"',
    'cscript //nologo "%~dp0BUILD_XLSM_SOFTWARE.vbs"',
    'exit /b 0',
  ].join('\r\n') + '\r\n';
}

function buildReadMeOfflineExcel(): string {
  return [
    'GAADIDISPATCH V18 100% DITTO OFFLINE APP + EXCEL SOFTWARE (.XLSM + 45 VBA MACROS)',
    '================================================================================',
    '',
    'OPTION A (1-CLICK AUTOMATIC .XLSM LAUNCHER - WINDOWS):',
    '1. Is poori ZIP ko ek folder mein Extract (Unzip) karein.',
    '2. LAUNCH_EXCEL_SOFTWARE.bat par double-click karein.',
    '3. Yeh seedha Standalone App Mode (100% Web-App Sidebar with all 22 Sheets, Desk Mode,',
    '   Date Workspace Bar, Draft 1/2/3, Quick Search Ctrl+K, F4 Popup, WhatsApp Alt+W,',
    '   Bulk 50-Truck Pad, Audit, Print Studio (Rule 55 / A5 Gate / A4-50%-B&W / Party Slips),',
    '   Loading Sequence (LIFO Bays) & Landscape PDF Export, EOD Wizard, SAP Horizon F8 & T-Code F9)',
    '   mein khulegi.',
    '   Shortcuts: [Ctrl+Enter] Run Demand | [F4] Quick Popup | [Ctrl+K] Search Anywhere',
    '              [Ctrl+E] 1-Line Express | [Alt+W] WhatsApp Paste | [Ctrl+M] Clone Truck',
    '              [F8] Switch App/SAP/Excel | [F9] T-Code Search | [Ctrl+Q] App Home | [F1] Guide',
    '   (Pehli baar Trust Center warning aaye toh Excel -> File -> Options -> Trust Center ->',
    '   Macro Settings -> "Trust access to the VBA project object model" tick karein).',
    '',
    'OPTION B (MANUAL ALT+F11):',
    '1. GaadiDispatch_Workbook.xlsx ko Excel mein kholein.',
    '2. Alt+F11 -> File -> Import File se 8 .bas files (Mod1..Mod8) import karein.',
    '3. ThisWorkbook module mein VBA_Modules/ThisWorkbook_AppMode_Event.txt paste karein.',
    '4. Alt+F8 -> Setup_Demand_System Run karein -> Save As .xlsm karein.',
  ].join('\r\n') + '\r\n';
}

export async function exportCompleteOfflineExcelSoftwareZip(
  params: FullWorkbookExportParams
): Promise<string> {
  const [xlsxBuffer, suite] = await Promise.all([
    buildFullWorkbookExcelBuffer(params),
    buildSplitV17VbaModules({ includeAttributeHeader: true }),
  ]);

  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(
    now.getHours()
  )}${pad(now.getMinutes())}`;
  const fileName = `GaadiDispatch_Offline_Excel_Software_${stamp}.zip`;

  const blob = await createZipArchiveBlob([
    { path: 'GaadiDispatch_Workbook.xlsx', data: xlsxBuffer },
    ...suite.modules.map((m) => ({
      path: `VBA_Modules/${m.fileName}`,
      data: m.code,
    })),
    {
      path: 'VBA_Modules/ThisWorkbook_AppMode_Event.txt',
      data: THISWORKBOOK_APP_EVENT_VBA.replace(/\r?\n/g, '\r\n'),
    },
    {
      path: 'VBA_Modules/Demand_View_AutoSave_Event.txt',
      data: DEMAND_VIEW_AUTOSAVE_EVENT_VBA.replace(/\r?\n/g, '\r\n'),
    },
    { path: 'BUILD_XLSM_SOFTWARE.vbs', data: buildWindowsXlsmAssemblerVbs() },
    { path: 'LAUNCH_EXCEL_SOFTWARE.bat', data: buildLaunchBatScript() },
    { path: 'READ_ME_OFFLINE_EXCEL.txt', data: buildReadMeOfflineExcel() },
  ]);

  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
  return fileName;
}

