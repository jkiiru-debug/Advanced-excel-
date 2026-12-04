import type { CellStyle, CellValue, SheetData, WorkbookModel } from '../types/excel';
import { normalizeSheetGrid } from './workbook';

export interface WorkbookPresetMeta {
  id: string;
  name: string;
  category: 'Financial' | 'Operations' | 'HR & Payroll' | 'Sales & Analytics' | 'Education' | 'Project Management';
  description: string;
  sheetCount: number;
  formulaCount: number;
  buildWorkbook: (ownerId?: string, workspaceId?: string) => WorkbookModel;
}

function makeSheet(
  name: string,
  rows: CellValue[][],
  cellStyles: Record<string, CellStyle> = {},
  colWidths: Record<number, number> = {},
): SheetData {
  return normalizeSheetGrid(
    {
      id: `sheet_${name.toLowerCase().replace(/[^a-z0-9]/g, '_')}_${Math.random().toString(36).slice(2, 6)}`,
      name,
      rows,
      colWidths,
      rowHeights: {},
      cellStyles,
      frozenRows: 1,
      frozenCols: 0,
    },
    Math.max(rows.length + 5, 22),
    Math.max(...rows.map((r) => r.length), 8),
  );
}

function wrapWorkbook(
  id: string,
  name: string,
  folder: string,
  description: string,
  sheets: SheetData[],
  ownerId = 'local_user',
  workspaceId = 'ws_personal',
): WorkbookModel {
  const now = new Date().toISOString();
  return {
    id: `${id}_${Date.now()}`,
    name,
    folder,
    description,
    workspaceId,
    ownerId,
    activeSheet: sheets[0].name,
    sheets,
    editorIds: [],
    viewerIds: [],
    versionCount: 1,
    createdAt: now,
    updatedAt: now,
  };
}

export const WORKBOOK_PRESETS: WorkbookPresetMeta[] = [
  {
    id: 'financial-statements-suite',
    name: 'Three-Statement Financial Model (P&L, Balance Sheet, Cash Flow)',
    category: 'Financial',
    description: 'Integrated quarterly Profit & Loss, Balance Sheet check, and Operating Cash Flow bridge with live formulas.',
    sheetCount: 3,
    formulaCount: 28,
    buildWorkbook: (ownerId, workspaceId) => {
      const plSheet = makeSheet(
        'Profit_and_Loss',
        [
          ['Line Item', 'Q1 Actual', 'Q2 Actual', 'Q3 Actual', 'Q4 Forecast', 'FY Total', 'YoY Margin / Share'],
          ['Subscription Revenue', 420000, 468000, 515000, 580000, '=SUM(B2:E2)', '=F2/$F$4'],
          ['Enterprise Services', 110000, 124000, 138000, 152000, '=SUM(B3:E3)', '=F3/$F$4'],
          ['Total Revenue', '=SUM(B2:B3)', '=SUM(C2:C3)', '=SUM(D2:D3)', '=SUM(E2:E3)', '=SUM(B4:E4)', '=F4/F4'],
          ['Cost of Revenue (COGS)', 128000, 139000, 149000, 162000, '=SUM(B5:E5)', '=F5/$F$4'],
          ['Gross Profit', '=B4-B5', '=C4-C5', '=D4-D5', '=E4-E5', '=SUM(B6:E6)', '=F6/F4'],
          ['Research & Development', 112000, 118000, 126000, 132000, '=SUM(B7:E7)', '=F7/$F$4'],
          ['Sales & Marketing', 94000, 104000, 112000, 125000, '=SUM(B8:E8)', '=F8/$F$4'],
          ['General & Administrative', 62000, 64000, 67000, 71000, '=SUM(B9:E9)', '=F9/$F$4'],
          ['Total Operating Expenses', '=SUM(B7:B9)', '=SUM(C7:C9)', '=SUM(D7:D9)', '=SUM(E7:E9)', '=SUM(B10:E10)', '=F10/$F$4'],
          ['EBITDA', '=B6-B10', '=C6-C10', '=D6-D10', '=E6-E10', '=SUM(B11:E11)', '=F11/F4'],
          ['Corporate Tax (21%)', '=MAX(0,B11*0.21)', '=MAX(0,C11*0.21)', '=MAX(0,D11*0.21)', '=MAX(0,E11*0.21)', '=SUM(B12:E12)', '=F12/F4'],
          ['Net Income', '=B11-B12', '=C11-C12', '=D11-D12', '=E11-E12', '=SUM(B13:E13)', '=F13/F4'],
        ],
        {
          A1: { bold: true }, B1: { bold: true, align: 'right' }, C1: { bold: true, align: 'right' },
          D1: { bold: true, align: 'right' }, E1: { bold: true, align: 'right' }, F1: { bold: true, align: 'right' }, G1: { bold: true, align: 'right' },
          B4: { bold: true, format: 'currency' }, C4: { bold: true, format: 'currency' }, D4: { bold: true, format: 'currency' }, E4: { bold: true, format: 'currency' }, F4: { bold: true, format: 'currency' },
          B6: { bold: true, format: 'currency' }, C6: { bold: true, format: 'currency' }, D6: { bold: true, format: 'currency' }, E6: { bold: true, format: 'currency' }, F6: { bold: true, format: 'currency' },
          B13: { bold: true, format: 'currency' }, C13: { bold: true, format: 'currency' }, D13: { bold: true, format: 'currency' }, E13: { bold: true, format: 'currency' }, F13: { bold: true, format: 'currency' },
          G2: { format: 'percent' }, G3: { format: 'percent' }, G4: { format: 'percent' }, G5: { format: 'percent' },
          G6: { format: 'percent', bold: true }, G7: { format: 'percent' }, G8: { format: 'percent' }, G9: { format: 'percent' },
          G10: { format: 'percent' }, G11: { format: 'percent', bold: true }, G12: { format: 'percent' }, G13: { format: 'percent', bold: true },
        },
        { 0: 230, 1: 120, 2: 120, 3: 120, 4: 120, 5: 130, 6: 135 },
      );

      const bsSheet = makeSheet(
        'Balance_Sheet',
        [
          ['Account', 'Category', 'Opening FY', 'Closing FY', 'Change'],
          ['Cash & Equivalents', 'Asset', 640000, 915000, '=D2-C2'],
          ['Accounts Receivable', 'Asset', 215000, 264000, '=D3-C3'],
          ['Prepaid & Cloud Credits', 'Asset', 48000, 54000, '=D4-C4'],
          ['Property & Equipment (Net)', 'Asset', 192000, 210000, '=D5-C5'],
          ['Total Assets', 'Summary', '=SUM(C2:C5)', '=SUM(D2:D5)', '=D6-C6'],
          ['Accounts Payable', 'Liability', 112000, 134000, '=D7-C7'],
          ['Deferred Revenue', 'Liability', 240000, 318000, '=D8-C8'],
          ['Long-Term Debt', 'Liability', 150000, 120000, '=D9-C9'],
          ['Total Liabilities', 'Summary', '=SUM(C7:C9)', '=SUM(D7:D9)', '=D10-C10'],
          ['Common Stock & APIC', 'Equity', 400000, 400000, '=D11-C11'],
          ['Retained Earnings', 'Equity', 193000, '=C12+Profit_and_Loss!F13', '=D12-C12'],
          ['Total Equity', 'Summary', '=SUM(C11:C12)', '=SUM(D11:D12)', '=D13-C13'],
          ['Liabilities + Equity', 'Check', '=C10+C13', '=D10+D13', '=D14-C14'],
          ['Balance Check (Assets - L&E)', 'Audit', '=C6-C14', '=D6-D14', '=IF(ABS(D15)<1,"BALANCED","CHECK")'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true, align: 'right' }, D1: { bold: true, align: 'right' }, E1: { bold: true, align: 'right' },
          C6: { bold: true, format: 'currency' }, D6: { bold: true, format: 'currency' }, E6: { bold: true, format: 'currency' },
          C10: { bold: true, format: 'currency' }, D10: { bold: true, format: 'currency' }, E10: { bold: true, format: 'currency' },
          C13: { bold: true, format: 'currency' }, D13: { bold: true, format: 'currency' }, E13: { bold: true, format: 'currency' },
          C14: { bold: true, format: 'currency' }, D14: { bold: true, format: 'currency' }, E14: { bold: true, format: 'currency' },
        },
        { 0: 220, 1: 110, 2: 125, 3: 135, 4: 130 },
      );

      const cfSheet = makeSheet(
        'Cash_Flow',
        [
          ['Cash Flow Component', 'FY Amount', 'Notes'],
          ['Net Income (from P&L)', '=Profit_and_Loss!F13', 'Cross-sheet link'],
          ['Depreciation & Amortization', 42000, 'Non-cash add-back'],
          ['Change in Accounts Receivable', '=-Balance_Sheet!E3', 'Working capital impact'],
          ['Change in Accounts Payable', '=Balance_Sheet!E7', 'Working capital impact'],
          ['Change in Deferred Revenue', '=Balance_Sheet!E8', 'Upfront annual billings'],
          ['Operating Cash Flow', '=SUM(B2:B6)', 'Cash generated from operations'],
          ['Capital Expenditures', -60000, 'Equipment & infrastructure'],
          ['Debt Repayment', '=Balance_Sheet!E9', 'Principal reduction'],
          ['Net Change in Cash', '=B7+B8+B9', 'Total net cash flow'],
        ],
        {
          A1: { bold: true }, B1: { bold: true, align: 'right' }, C1: { bold: true },
          B2: { format: 'currency' }, B3: { format: 'currency' }, B4: { format: 'currency' }, B5: { format: 'currency' },
          B6: { format: 'currency' }, B7: { bold: true, format: 'currency' }, B8: { format: 'currency' },
          B9: { format: 'currency' }, B10: { bold: true, format: 'currency' },
        },
        { 0: 240, 1: 140, 2: 240 },
      );

      return wrapWorkbook(
        'fin_suite',
        'Three-Statement Financial Model',
        'Finance',
        'Integrated P&L, Balance Sheet, and Cash Flow Statement',
        [plSheet, bsSheet, cfSheet],
        ownerId,
        workspaceId,
      );
    },
  },
  {
    id: 'employee-payroll',
    name: 'Employee Payroll & Statutory Deductions Workbook',
    category: 'HR & Payroll',
    description: 'Calculates gross pay, overtime, federal tax brackets, 401(k) match, and net disbursements across departments.',
    sheetCount: 2,
    formulaCount: 24,
    buildWorkbook: (ownerId, workspaceId) => {
      const payrollSheet = makeSheet(
        'Payroll_Register',
        [
          ['Emp ID', 'Employee Name', 'Department', 'Base Monthly', 'Overtime Hrs', 'Hourly OT Rate', 'Gross Pay', 'Tax (18%)', '401k (5%)', 'Net Pay'],
          ['EMP-101', 'Elena Rostova', 'Engineering', 9200, 6, 80, '=D2+(E2*F2)', '=G2*0.18', '=D2*0.05', '=G2-H2-I2'],
          ['EMP-102', 'Marcus Vance', 'Finance', 7800, 4, 65, '=D3+(E3*F3)', '=G3*0.18', '=D3*0.05', '=G3-H3-I3'],
          ['EMP-103', 'Priya Nair', 'Product', 8600, 0, 72, '=D4+(E4*F4)', '=G4*0.18', '=D4*0.05', '=G4-H4-I4'],
          ['EMP-104', 'David Chen', 'Sales', 6900, 10, 58, '=D5+(E5*F5)', '=G5*0.18', '=D5*0.05', '=G5-H5-I5'],
          ['EMP-105', 'Sofia Alvarez', 'Operations', 6400, 8, 54, '=D6+(E6*F6)', '=G6*0.18', '=D6*0.05', '=G6-H6-I6'],
          ['EMP-106', 'Liam OConnor', 'Engineering', 9500, 2, 82, '=D7+(E7*F7)', '=G7*0.18', '=D7*0.05', '=G7-H7-I7'],
          ['TOTAL', '', '', '=SUM(D2:D7)', '=SUM(E2:E7)', '=AVERAGE(F2:F7)', '=SUM(G2:G7)', '=SUM(H2:H7)', '=SUM(I2:I7)', '=SUM(J2:J7)'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true },
          G1: { bold: true }, H1: { bold: true }, I1: { bold: true }, J1: { bold: true },
          D8: { bold: true, format: 'currency' }, G8: { bold: true, format: 'currency' },
          H8: { bold: true, format: 'currency' }, I8: { bold: true, format: 'currency' }, J8: { bold: true, format: 'currency' },
        },
        { 0: 95, 1: 145, 2: 115, 3: 115, 4: 105, 5: 115, 6: 115, 7: 105, 8: 105, 9: 115 },
      );

      const deptSheet = makeSheet(
        'Department_Summary',
        [
          ['Department', 'Headcount', 'Total Gross Pay', 'Total Net Pay', 'Share of Payroll'],
          ['Engineering', '=COUNTIF(Payroll_Register!C2:C7,A2)', '=SUMIF(Payroll_Register!C2:C7,A2,Payroll_Register!G2:G7)', '=SUMIF(Payroll_Register!C2:C7,A2,Payroll_Register!J2:J7)', '=C2/$C$7'],
          ['Finance', '=COUNTIF(Payroll_Register!C2:C7,A3)', '=SUMIF(Payroll_Register!C2:C7,A3,Payroll_Register!G2:G7)', '=SUMIF(Payroll_Register!C2:C7,A3,Payroll_Register!J2:J7)', '=C3/$C$7'],
          ['Product', '=COUNTIF(Payroll_Register!C2:C7,A4)', '=SUMIF(Payroll_Register!C2:C7,A4,Payroll_Register!G2:G7)', '=SUMIF(Payroll_Register!C2:C7,A4,Payroll_Register!J2:J7)', '=C4/$C$7'],
          ['Sales', '=COUNTIF(Payroll_Register!C2:C7,A5)', '=SUMIF(Payroll_Register!C2:C7,A5,Payroll_Register!G2:G7)', '=SUMIF(Payroll_Register!C2:C7,A5,Payroll_Register!J2:J7)', '=C5/$C$7'],
          ['Operations', '=COUNTIF(Payroll_Register!C2:C7,A6)', '=SUMIF(Payroll_Register!C2:C7,A6,Payroll_Register!G2:G7)', '=SUMIF(Payroll_Register!C2:C7,A6,Payroll_Register!J2:J7)', '=C6/$C$7'],
          ['All Departments', '=SUM(B2:B6)', '=SUM(C2:C6)', '=SUM(D2:D6)', '=SUM(E2:E6)'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true }, E1: { bold: true },
          C7: { bold: true, format: 'currency' }, D7: { bold: true, format: 'currency' }, E7: { bold: true, format: 'percent' },
          E2: { format: 'percent' }, E3: { format: 'percent' }, E4: { format: 'percent' }, E5: { format: 'percent' }, E6: { format: 'percent' },
        },
        { 0: 150, 1: 100, 2: 140, 3: 140, 4: 130 },
      );

      return wrapWorkbook(
        'payroll',
        'Employee Payroll Register',
        'HR & Payroll',
        'Automated gross-to-net payroll calculation and department cost rollup',
        [payrollSheet, deptSheet],
        ownerId,
        workspaceId,
      );
    },
  },
  {
    id: 'sales-performance',
    name: 'Regional Sales Performance & Quota Tracker',
    category: 'Sales & Analytics',
    description: 'Tracks regional deals, quota attainment percentages, commission tiers, and top-performing channels.',
    sheetCount: 2,
    formulaCount: 22,
    buildWorkbook: (ownerId, workspaceId) => {
      const salesSheet = makeSheet(
        'Sales_Ledger',
        [
          ['Month', 'Region', 'Channel', 'Units Sold', 'Unit Price', 'Revenue', 'Quota', 'Attainment', 'Commission (6%)'],
          ['2026-01', 'North America', 'Direct', 142, 490, '=D2*E2', 65000, '=F2/G2', '=IF(H2>=1,F2*0.06,F2*0.03)'],
          ['2026-01', 'EMEA', 'Partner', 98, 460, '=D3*E3', 50000, '=F3/G3', '=IF(H3>=1,F3*0.06,F3*0.03)'],
          ['2026-02', 'North America', 'Direct', 165, 490, '=D4*E4', 70000, '=F4/G4', '=IF(H4>=1,F4*0.06,F4*0.03)'],
          ['2026-02', 'APAC', 'Self-Serve', 112, 440, '=D5*E5', 45000, '=F5/G5', '=IF(H5>=1,F5*0.06,F5*0.03)'],
          ['2026-03', 'EMEA', 'Direct', 134, 480, '=D6*E6', 60000, '=F6/G6', '=IF(H6>=1,F6*0.06,F6*0.03)'],
          ['2026-03', 'LATAM', 'Partner', 74, 420, '=D7*E7', 35000, '=F7/G7', '=IF(H7>=1,F7*0.06,F7*0.03)'],
          ['2026-04', 'North America', 'Enterprise', 188, 520, '=D8*E8', 85000, '=F8/G8', '=IF(H8>=1,F8*0.06,F8*0.03)'],
          ['2026-04', 'APAC', 'Direct', 129, 460, '=D9*E9', 55000, '=F9/G9', '=IF(H9>=1,F9*0.06,F9*0.03)'],
          ['TOTAL', '', '', '=SUM(D2:D9)', '=AVERAGE(E2:E9)', '=SUM(F2:F9)', '=SUM(G2:G9)', '=F10/G10', '=SUM(I2:I9)'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true },
          F1: { bold: true }, G1: { bold: true }, H1: { bold: true }, I1: { bold: true },
          H2: { format: 'percent' }, H3: { format: 'percent' }, H4: { format: 'percent' }, H5: { format: 'percent' },
          H6: { format: 'percent' }, H7: { format: 'percent' }, H8: { format: 'percent' }, H9: { format: 'percent' },
          F10: { bold: true, format: 'currency' }, G10: { bold: true, format: 'currency' }, H10: { bold: true, format: 'percent' }, I10: { bold: true, format: 'currency' },
        },
        { 0: 95, 1: 125, 2: 110, 3: 95, 4: 95, 5: 115, 6: 110, 7: 105, 8: 125 },
      );

      const summarySheet = makeSheet(
        'Region_KPIs',
        [
          ['Region', 'Deal Count', 'Total Revenue', 'Total Quota', 'Variance'],
          ['North America', '=COUNTIF(Sales_Ledger!B2:B9,A2)', '=SUMIF(Sales_Ledger!B2:B9,A2,Sales_Ledger!F2:F9)', '=SUMIF(Sales_Ledger!B2:B9,A2,Sales_Ledger!G2:G9)', '=C2-D2'],
          ['EMEA', '=COUNTIF(Sales_Ledger!B2:B9,A3)', '=SUMIF(Sales_Ledger!B2:B9,A3,Sales_Ledger!F2:F9)', '=SUMIF(Sales_Ledger!B2:B9,A3,Sales_Ledger!G2:G9)', '=C3-D3'],
          ['APAC', '=COUNTIF(Sales_Ledger!B2:B9,A4)', '=SUMIF(Sales_Ledger!B2:B9,A4,Sales_Ledger!F2:F9)', '=SUMIF(Sales_Ledger!B2:B9,A4,Sales_Ledger!G2:G9)', '=C4-D4'],
          ['LATAM', '=COUNTIF(Sales_Ledger!B2:B9,A5)', '=SUMIF(Sales_Ledger!B2:B9,A5,Sales_Ledger!F2:F9)', '=SUMIF(Sales_Ledger!B2:B9,A5,Sales_Ledger!G2:G9)', '=C5-D5'],
          ['Total', '=SUM(B2:B5)', '=SUM(C2:C5)', '=SUM(D2:D5)', '=SUM(E2:E5)'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true }, E1: { bold: true },
          C6: { bold: true, format: 'currency' }, D6: { bold: true, format: 'currency' }, E6: { bold: true, format: 'currency' },
        },
        { 0: 140, 1: 100, 2: 130, 3: 130, 4: 130 },
      );

      return wrapWorkbook(
        'sales_perf',
        'Regional Sales Performance',
        'Sales & Analytics',
        'Sales ledger, quota attainment, commission tiers, and regional KPIs',
        [salesSheet, summarySheet],
        ownerId,
        workspaceId,
      );
    },
  },
  {
    id: 'inventory-management',
    name: 'Warehouse Inventory & Reorder Alert System',
    category: 'Operations',
    description: 'Tracks SKU stock levels, unit valuation, reorder points, and automatic restock status alerts.',
    sheetCount: 1,
    formulaCount: 16,
    buildWorkbook: (ownerId, workspaceId) => {
      const invSheet = makeSheet(
        'Inventory_Stock',
        [
          ['SKU', 'Item Description', 'Category', 'On Hand', 'Reorder Point', 'Unit Cost', 'Stock Value', 'Restock Status'],
          ['SKU-001', 'Industrial Barcode Scanner', 'Hardware', 48, 25, 185, '=D2*F2', '=IF(D2<=E2,"REORDER NOW","OPTIMAL")'],
          ['SKU-002', 'Thermal Shipping Labels (Roll)', 'Consumables', 18, 40, 24, '=D3*F3', '=IF(D3<=E3,"REORDER NOW","OPTIMAL")'],
          ['SKU-003', 'RFID Smart Pallet Tag (50pk)', 'Tracking', 95, 30, 62, '=D4*F4', '=IF(D4<=E4,"REORDER NOW","OPTIMAL")'],
          ['SKU-004', 'Heavy-Duty Steel Rack Shelf', 'Storage', 12, 15, 240, '=D5*F5', '=IF(D5<=E5,"REORDER NOW","OPTIMAL")'],
          ['SKU-005', 'Wireless Inventory Tablet', 'Hardware', 31, 12, 410, '=D6*F6', '=IF(D6<=E6,"REORDER NOW","OPTIMAL")'],
          ['SKU-006', 'Anti-Static Packaging Foam', 'Consumables', 140, 50, 14, '=D7*F7', '=IF(D7<=E7,"REORDER NOW","OPTIMAL")'],
          ['TOTAL / SUMMARY', '', '', '=SUM(D2:D7)', '', '=AVERAGE(F2:F7)', '=SUM(G2:G7)', '=COUNTIF(H2:H7,"REORDER NOW")&" Items Low"'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true },
          E1: { bold: true }, F1: { bold: true }, G1: { bold: true }, H1: { bold: true },
          G8: { bold: true, format: 'currency' },
        },
        { 0: 95, 1: 220, 2: 115, 3: 90, 4: 110, 5: 100, 6: 120, 7: 140 },
      );

      return wrapWorkbook(
        'inventory',
        'Warehouse Inventory Control',
        'Operations',
        'Real-time SKU valuation and automated reorder threshold flags',
        [invSheet],
        ownerId,
        workspaceId,
      );
    },
  },
  {
    id: 'budget-planner',
    name: 'Monthly Expenditure & Variance Budget Planner',
    category: 'Financial',
    description: 'Compares budgeted vs actual monthly expenses with variance %, overspend flags, and remaining runway.',
    sheetCount: 1,
    formulaCount: 18,
    buildWorkbook: (ownerId, workspaceId) => {
      const sheet = makeSheet(
        'Monthly_Budget',
        [
          ['Expense Category', 'Budgeted', 'Actual Spend', 'Variance ($)', 'Variance (%)', 'Status'],
          ['Cloud Infrastructure', 18500, 19420, '=B2-C2', '=(C2-B2)/B2', '=IF(C2>B2,"Over Budget","Within Budget")'],
          ['Software Licenses', 6400, 6150, '=B3-C3', '=(C3-B3)/B3', '=IF(C3>B3,"Over Budget","Within Budget")'],
          ['Office Lease & Utilities', 14000, 14000, '=B4-C4', '=(C4-B4)/B4', '=IF(C4>B4,"Over Budget","Within Budget")'],
          ['Digital Marketing', 22000, 24800, '=B5-C5', '=(C5-B5)/B5', '=IF(C5>B5,"Over Budget","Within Budget")'],
          ['Travel & Client Events', 7500, 5200, '=B6-C6', '=(C6-B6)/B6', '=IF(C6>B6,"Over Budget","Within Budget")'],
          ['Contractors & Advisory', 12000, 11100, '=B7-C7', '=(C7-B7)/B7', '=IF(C7>B7,"Over Budget","Within Budget")'],
          ['TOTAL', '=SUM(B2:B7)', '=SUM(C2:C7)', '=SUM(D2:D7)', '=(C8-B8)/B8', '=IF(C8>B8,"Net Overspend","On Track")'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true }, E1: { bold: true }, F1: { bold: true },
          E2: { format: 'percent' }, E3: { format: 'percent' }, E4: { format: 'percent' }, E5: { format: 'percent' },
          E6: { format: 'percent' }, E7: { format: 'percent' }, E8: { format: 'percent', bold: true },
          B8: { bold: true, format: 'currency' }, C8: { bold: true, format: 'currency' }, D8: { bold: true, format: 'currency' },
        },
        { 0: 200, 1: 120, 2: 120, 3: 120, 4: 115, 5: 140 },
      );

      return wrapWorkbook(
        'budget_planner',
        'Monthly Expenditure Budget',
        'Finance',
        'Departmental budget vs actuals with automated variance checks',
        [sheet],
        ownerId,
        workspaceId,
      );
    },
  },
  {
    id: 'academic-grading',
    name: 'Academic Grading & Weighted Rubric System',
    category: 'Education',
    description: 'Weighted GPA/score calculation across assignments, midterm, and final exam with letter grade thresholds.',
    sheetCount: 1,
    formulaCount: 15,
    buildWorkbook: (ownerId, workspaceId) => {
      const sheet = makeSheet(
        'Gradebook',
        [
          ['Student ID', 'Student Name', 'Assignments (30%)', 'Midterm (30%)', 'Final Exam (40%)', 'Weighted Score', 'Letter Grade'],
          ['STU-01', 'Amina Hassan', 92, 88, 94, '=C2*0.3+D2*0.3+E2*0.4', '=IF(F2>=90,"A",IF(F2>=80,"B",IF(F2>=70,"C",IF(F2>=60,"D","F"))))'],
          ['STU-02', 'Noah Bennett', 84, 79, 82, '=C3*0.3+D3*0.3+E3*0.4', '=IF(F3>=90,"A",IF(F3>=80,"B",IF(F3>=70,"C",IF(F3>=60,"D","F"))))'],
          ['STU-03', 'Chloe Park', 96, 94, 91, '=C4*0.3+D4*0.3+E4*0.4', '=IF(F4>=90,"A",IF(F4>=80,"B",IF(F4>=70,"C",IF(F4>=60,"D","F"))))'],
          ['STU-04', 'Mateo Silva', 71, 68, 74, '=C5*0.3+D5*0.3+E5*0.4', '=IF(F5>=90,"A",IF(F5>=80,"B",IF(F5>=70,"C",IF(F5>=60,"D","F"))))'],
          ['STU-05', 'Zara Brooks', 88, 85, 89, '=C6*0.3+D6*0.3+E6*0.4', '=IF(F6>=90,"A",IF(F6>=80,"B",IF(F6>=70,"C",IF(F6>=60,"D","F"))))'],
          ['CLASS AVG', '', '=AVERAGE(C2:C6)', '=AVERAGE(D2:D6)', '=AVERAGE(E2:E6)', '=AVERAGE(F2:F6)', '=COUNTIF(G2:G6,"A")&" A-Grades"'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true }, E1: { bold: true }, F1: { bold: true }, G1: { bold: true },
          F7: { bold: true, format: 'number' },
        },
        { 0: 100, 1: 150, 2: 135, 3: 120, 4: 125, 5: 125, 6: 115 },
      );

      return wrapWorkbook(
        'gradebook',
        'Academic Weighted Gradebook',
        'Education',
        'Weighted score rubric and automated letter grade assignment',
        [sheet],
        ownerId,
        workspaceId,
      );
    },
  },
  {
    id: 'project-tracker',
    name: 'Enterprise Project Delivery & Milestone Tracker',
    category: 'Project Management',
    description: 'Tracks deliverables, owner assignments, effort hours, budget burn, and completion metrics.',
    sheetCount: 1,
    formulaCount: 12,
    buildWorkbook: (ownerId, workspaceId) => {
      const sheet = makeSheet(
        'Project_Milestones',
        [
          ['Task ID', 'Deliverable', 'Owner', 'Est. Hours', 'Logged Hours', 'Completion %', 'Status', 'Schedule Health'],
          ['PRJ-01', 'Core Schema Migration', 'E. Rostova', 40, 40, 1, 'Completed', '=IF(E2>D2,"Over Estimate","On Budget")'],
          ['PRJ-02', 'API Gateway Hardening', 'L. OConnor', 32, 28, 0.9, 'In Progress', '=IF(E3>D3,"Over Estimate","On Budget")'],
          ['PRJ-03', 'Executive KPI Dashboard', 'P. Nair', 48, 52, 0.85, 'In Progress', '=IF(E4>D4,"Over Estimate","On Budget")'],
          ['PRJ-04', 'Automated QA Suite', 'M. Vance', 24, 12, 0.5, 'In Progress', '=IF(E5>D5,"Over Estimate","On Budget")'],
          ['PRJ-05', 'Production Cutover', 'S. Alvarez', 16, 0, 0, 'Planned', '=IF(E6>D6,"Over Estimate","On Budget")'],
          ['SUMMARY', '', '', '=SUM(D2:D6)', '=SUM(E2:E6)', '=AVERAGE(F2:F6)', '=COUNTIF(G2:G6,"Completed")&"/5 Done"', ''],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true },
          E1: { bold: true }, F1: { bold: true }, G1: { bold: true }, H1: { bold: true },
          F2: { format: 'percent' }, F3: { format: 'percent' }, F4: { format: 'percent' }, F5: { format: 'percent' }, F6: { format: 'percent' }, F7: { format: 'percent', bold: true },
        },
        { 0: 90, 1: 210, 2: 120, 3: 100, 4: 110, 5: 110, 6: 120, 7: 130 },
      );

      return wrapWorkbook(
        'project_tracker',
        'Project Delivery Tracker',
        'Projects',
        'Milestone effort tracking and schedule variance alerts',
        [sheet],
        ownerId,
        workspaceId,
      );
    },
  },
  {
    id: 'revenue-forecasting',
    name: '12-Month SaaS Revenue Forecasting Model',
    category: 'Financial',
    description: 'Models MRR compounding growth, churn rate, net new ARR, and annualized run-rate projections.',
    sheetCount: 1,
    formulaCount: 24,
    buildWorkbook: (ownerId, workspaceId) => {
      const sheet = makeSheet(
        'SaaS_Forecast',
        [
          ['Month', 'Starting MRR', 'New Business MRR', 'Churned MRR (2.5%)', 'Ending MRR', 'Annualized Run Rate'],
          ['Month 1', 120000, 14000, '=B2*0.025', '=B2+C2-D2', '=E2*12'],
          ['Month 2', '=E2', 15500, '=B3*0.025', '=B3+C3-D3', '=E3*12'],
          ['Month 3', '=E3', 17000, '=B4*0.025', '=B4+C4-D4', '=E4*12'],
          ['Month 4', '=E4', 18500, '=B5*0.025', '=B5+C5-D5', '=E5*12'],
          ['Month 5', '=E5', 20000, '=B6*0.025', '=B6+C6-D6', '=E6*12'],
          ['Month 6', '=E6', 22000, '=B7*0.025', '=B7+C7-D7', '=E7*12'],
          ['TOTAL / ENDING', '', '=SUM(C2:C7)', '=SUM(D2:D7)', '=E7', '=F7'],
        ],
        {
          A1: { bold: true }, B1: { bold: true }, C1: { bold: true }, D1: { bold: true }, E1: { bold: true }, F1: { bold: true },
          B2: { format: 'currency' }, C2: { format: 'currency' }, D2: { format: 'currency' }, E2: { format: 'currency' }, F2: { format: 'currency' },
          C8: { bold: true, format: 'currency' }, D8: { bold: true, format: 'currency' }, E8: { bold: true, format: 'currency' }, F8: { bold: true, format: 'currency' },
        },
        { 0: 130, 1: 130, 2: 145, 3: 150, 4: 135, 5: 165 },
      );

      return wrapWorkbook(
        'saas_forecast',
        'SaaS MRR Forecast Model',
        'Finance',
        'Compounding MRR, churn drag, and ARR run-rate projection',
        [sheet],
        ownerId,
        workspaceId,
      );
    },
  },
];
