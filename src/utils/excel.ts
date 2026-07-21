/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import ExcelJS from 'exceljs';
import { FileData, DEPOT_CODES, Category } from '../types';

/**
 * Generates an Excel Workbook for a single date's grouped data.
 * Returns a Promise that resolves to a Blob representing the .xlsx file.
 */
export async function generateExcelReport(
  date: string,
  groupedData: Record<Category, FileData[]>
): Promise<Blob> {
  const workbook = new ExcelJS.Workbook();
  const categories: Category[] = ['KSRTC', 'Chalo', 'Chalo Swift', 'KURTC'];

  // Add category sheets
  categories.forEach((category) => {
    const sheetData = groupedData[category] || [];
    const ws = workbook.addWorksheet(category);

    // Set column definitions
    ws.columns = [
      { header: 'Sl Number', key: 'sl', width: 12 },
      { header: 'File Name', key: 'fileName', width: 35 },
      { header: 'Depot Name', key: 'depotName', width: 15 },
      { header: 'Date', key: 'date', width: 12 },
      { header: 'No. of Employees', key: 'employeeCount', width: 18 },
      { header: 'Consolidated Amount', key: 'consolidatedAmount', width: 22 },
      { header: 'Audited Amount', key: 'auditedAmount', width: 18 }
    ];

    // Style Header Row (First Row)
    const headerRow = ws.getRow(1);
    headerRow.font = { bold: true };
    headerRow.height = 24;
    headerRow.alignment = { vertical: 'middle', horizontal: 'center' };

    // Fill data
    sheetData.forEach((file, idx) => {
      const row = ws.addRow({
        sl: idx + 1,
        fileName: file.fileName,
        depotName: file.depotName,
        date: file.date,
        employeeCount: file.employeeCount,
        consolidatedAmount: file.consolidatedAmount ?? '',
        auditedAmount: file.auditedAmount
      });

      // Highlight row yellow if consolidatedAmount and auditedAmount mismatch
      if (file.consolidatedAmount !== null && file.consolidatedAmount !== file.auditedAmount) {
        row.eachCell({ includeEmpty: true }, (cell) => {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFFF00' } // Bright Yellow
          };
        });
      }
    });

    // Format numbers
    ws.eachRow((row, rowNumber) => {
      if (rowNumber > 1) {
        // Consolidated Amount
        const col6 = row.getCell(6);
        if (typeof col6.value === 'number') {
          col6.numFmt = '#,##0.00';
        }
        // Audited Amount
        const col7 = row.getCell(7);
        if (typeof col7.value === 'number') {
          col7.numFmt = '#,##0.00';
        }
      }
    });
  });

  // Create consolidation sheets
  categories.forEach((category) => {
    const sheetData = groupedData[category] || [];
    const ws = workbook.addWorksheet(`${category} Consolidation`);

    // Set column definitions
    ws.columns = [
      { header: 'Sl Number', key: 'sl', width: 12 },
      { header: 'Depot Code', key: 'depotCode', width: 16 },
      { header: 'No. of Employees', key: 'employeeCount', width: 18 },
      { header: 'Audited Amount', key: 'auditedAmount', width: 18 }
    ];

    // Style header row
    const headerRow = ws.getRow(1);
    headerRow.font = { bold: true };
    headerRow.height = 24;
    headerRow.alignment = { vertical: 'middle', horizontal: 'center' };

    // Write all pre-defined depot codes (95 in total)
    DEPOT_CODES.forEach((depotCode, idx) => {
      const match = sheetData.find(
        (f) => f.depotName.toUpperCase() === depotCode.toUpperCase()
      );

      const row = ws.addRow({
        sl: idx + 1,
        depotCode: depotCode,
        employeeCount: match ? match.employeeCount : '',
        auditedAmount: match ? match.auditedAmount : ''
      });

      // Align depot codes to center
      row.getCell(2).alignment = { horizontal: 'center' };
      
      // Format Audited Amount to currency
      const col4 = row.getCell(4);
      if (typeof col4.value === 'number') {
        col4.numFmt = '#,##0.00';
      }
    });
  });

  // Apply borders & auto-fit columns in all sheets
  workbook.worksheets.forEach((ws) => {
    // Add thin borders to all populated cells
    ws.eachRow({ includeEmpty: true }, (row) => {
      row.eachCell({ includeEmpty: true }, (cell) => {
        cell.border = {
          top: { style: 'thin', color: { argb: 'D3D3D3' } },
          left: { style: 'thin', color: { argb: 'D3D3D3' } },
          bottom: { style: 'thin', color: { argb: 'D3D3D3' } },
          right: { style: 'thin', color: { argb: 'D3D3D3' } }
        };
      });
    });

    // Auto-adjust column widths
    ws.columns.forEach((column) => {
      let maxLength = 0;
      column.eachCell?.({ includeEmpty: true }, (cell) => {
        if (cell.value !== null && cell.value !== undefined) {
          const valStr = cell.value.toString();
          if (valStr.length > maxLength) {
            maxLength = valStr.length;
          }
        }
      });
      column.width = Math.min(Math.max(maxLength + 3, 12), 50);
    });
  });

  // Write workbook to a buffer, convert to Blob
  const buffer = await workbook.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
}
