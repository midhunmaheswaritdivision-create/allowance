import React, { useState, useRef } from 'react';
import { Upload, FileDown, Loader2, AlertCircle, RefreshCw, FileText } from 'lucide-react';
import ExcelJS from 'exceljs';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import JSZip from 'jszip';
import Papa from 'papaparse';

interface PdfCreatorProps {}

interface DepotData {
  depotName: string;
  category: string;
  records: any[];
}

export default function PdfCreator({}: PdfCreatorProps) {
  const [isDragging, setIsDragging] = useState(false);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [depotGroups, setDepotGroups] = useState<{ [key: string]: DepotData }>({});
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleDrag = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === 'dragenter' || e.type === 'dragover') {
      setIsDragging(true);
    } else if (e.type === 'dragleave') {
      setIsDragging(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      processFile(e.dataTransfer.files[0]);
    }
  };

  const handleFileSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      processFile(e.target.files[0]);
    }
  };

  const processFile = async (file: File) => {
    if (!file.name.toLowerCase().endsWith('.xlsx') && !file.name.toLowerCase().endsWith('.csv')) {
      setError('Please upload a valid Excel (.xlsx) or CSV (.csv) file.');
      return;
    }

    setIsLoading(true);
    setError(null);
    setDepotGroups({});

    try {
      const workbook = new ExcelJS.Workbook();
      
      if (file.name.toLowerCase().endsWith('.csv')) {
        const text = await file.text();
        const sheet = workbook.addWorksheet('Sheet1');
        const parsed = Papa.parse(text, { skipEmptyLines: false });
        if (parsed.data) {
           parsed.data.forEach((row: any) => {
              sheet.addRow(row);
           });
        }
      } else {
        const buffer = await file.arrayBuffer();
        await workbook.xlsx.load(buffer);
      }

      const groups: any = {};

      workbook.eachSheet((sheet) => {
        const cat = sheet.name;
        
        // Skip purely consolidation sheets if needed, but we can also just let it parse them if they have depot names
        // But the user might want data from the consolidated sheet, too.

        // Check for Matrix format (Consolidated format with dates on row X and No./Amnt on row X+1)
        function extractHeaderVal(cellVal: any) {
           if (cellVal && typeof cellVal === 'object' && 'richText' in cellVal) {
             return cellVal.richText.map((t: any) => t.text).join('');
           } else if (cellVal && typeof cellVal === 'object' && 'result' in cellVal) {
             let res = cellVal.result;
             return res !== null && res !== undefined ? res.toString() : '';
           } else if (cellVal !== null && cellVal !== undefined) {
             return cellVal.toString();
           }
           return '';
        };

        let matrixHeaderRowIdx = -1;
        let bestNoCount = 0;
        
        for (let r = 1; r <= 10; r++) {
            let count = 0;
            const rData = sheet.getRow(r);
            rData.eachCell(cell => {
                const v = extractHeaderVal(cell.value).toLowerCase().trim();
                if (v === 'no.' || v === 'no' || v.includes('employ')) count++;
            });
            if (count > bestNoCount) {
                bestNoCount = count;
                matrixHeaderRowIdx = r;
            }
        }

        if (bestNoCount >= 10 && matrixHeaderRowIdx > 1) { // likely matrix format if more than 10 days
           const r1 = sheet.getRow(matrixHeaderRowIdx - 1);
           const r2 = sheet.getRow(matrixHeaderRowIdx);
           
           let unitCol = -1, nameCol = -1, codeCol = -1;
           r1.eachCell((cell, colNumber) => {
               let val = extractHeaderVal(cell.value).toLowerCase().trim();
               if (val === 'unit' || val === 'depot') unitCol = colNumber;
               if (val === 'name') nameCol = colNumber;
               if (val === 'code') codeCol = colNumber;
           });
           
           if (unitCol === -1) unitCol = 2; // Default to 2
           if (codeCol === -1) codeCol = 3;
           if (nameCol === -1) nameCol = 4;
           
           const dateCols: { col: number, dateStr: string }[] = [];
           r1.eachCell((cell, colNumber) => {
               let val: any = cell.value;
               let valStr = '';
               if (val && typeof val === 'object' && val instanceof Date) {
                  valStr = `${val.getUTCDate().toString().padStart(2, '0')}-${(val.getUTCMonth()+1).toString().padStart(2, '0')}-${val.getUTCFullYear()}`;
               } else if (val && typeof val === 'object' && 'result' in val) {
                  let res = val.result;
                  if (res instanceof Date) {
                     valStr = `${res.getUTCDate().toString().padStart(2, '0')}-${(res.getUTCMonth()+1).toString().padStart(2, '0')}-${res.getUTCFullYear()}`;
                  } else {
                     valStr = res !== null && res !== undefined ? res.toString().trim() : '';
                  }
               } else if (val && typeof val === 'object' && 'richText' in val) {
                  valStr = val.richText.map((t: any) => t.text).join('').trim();
               } else {
                  valStr = val?.toString().trim() || '';
               }
               if (valStr && !['sl no', 'unit', 'code', 'name', 'total'].includes(valStr.toLowerCase())) {
                   dateCols.push({ col: colNumber, dateStr: valStr });
               }
           });
           
           sheet.eachRow((row, rowNumber) => {
              if (rowNumber <= matrixHeaderRowIdx) return;
              const unit = row.getCell(unitCol).value?.toString().trim();
              if (!unit || unit.toLowerCase() === 'total') return;
              
              const name = row.getCell(nameCol).value?.toString().trim() || unit;
              const code = row.getCell(codeCol).value?.toString().trim() || '';
              
              if (!groups[unit]) {
                 groups[unit] = { depotName: unit, category: cat, records: [] };
              }
              
              for (const dc of dateCols) {
                 function extractVal(cellVal: any) {
                    if (cellVal && typeof cellVal === 'object' && 'richText' in cellVal) {
                      return cellVal.richText.map((t: any) => t.text).join('');
                    } else if (cellVal && typeof cellVal === 'object' && 'result' in cellVal) {
                      let res = cellVal.result;
                      if (res instanceof Date) return res.toISOString();
                      return res !== null && res !== undefined ? res.toString() : '';
                    } else if (cellVal && typeof cellVal === 'object' && cellVal instanceof Date) {
                      return cellVal.toISOString();
                    } else if (cellVal !== null && cellVal !== undefined) {
                      return cellVal.toString();
                    }
                    return '';
                 };

                 let noCol = dc.col;
                 let amntCol = dc.col + 1;
                 
                 const h2_curr = extractHeaderVal(r2.getCell(dc.col).value).toLowerCase().trim();
                 const h2_prev = extractHeaderVal(r2.getCell(dc.col - 1).value).toLowerCase().trim();
                 
                 if (h2_curr.includes('amnt') || h2_curr.includes('amount')) {
                    amntCol = dc.col;
                    noCol = dc.col - 1;
                 } else if (h2_curr === 'no.' || h2_curr === 'no' || h2_curr.includes('employ')) {
                    noCol = dc.col;
                    amntCol = dc.col + 1;
                 } else if (h2_prev === 'no.' || h2_prev === 'no' || h2_prev.includes('employ')) {
                    noCol = dc.col - 1;
                    amntCol = dc.col;
                 }

                 let noVal = extractVal(row.getCell(noCol).value);
                 let amntVal = extractVal(row.getCell(amntCol).value);
                 
                 // only push if there's actual data?
                 // the original loop processes even empty cells, but filtering later.
                 groups[unit].records.push({
                    'Unit': unit,
                    'Name': name,
                    'Code': code,
                    'Date': dc.dateStr,
                    'No.': noVal,
                    'Amnt': amntVal
                 });
              }
           });
           
           return; // move to next sheet
        }

        // Find headers
        let headerRowIdx = 1;
        let depotNameIdx = -1;
        let bestScore = -1;
        
        for (let r = 1; r <= 10; r++) {
          const rData = sheet.getRow(r);
          let score = 0;
          rData.eachCell((cell) => {
            const val = cell.value?.toString().toLowerCase() || '';
            if (val.includes('date')) score++;
            if (val.includes('depot') || val.includes('unit') || val.includes('code')) score++;
            if (val.includes('amount') || val.includes('amnt')) score++;
            if (val.includes('name')) score++;
            if (val === 'no' || val === 'no.' || val.includes('employ')) score++;
          });
          if (score > bestScore) {
            bestScore = score;
            headerRowIdx = r;
          }
        }

        const headerRow = sheet.getRow(headerRowIdx);
        
        headerRow.eachCell((cell, colNumber) => {
          const val = cell.value?.toString().toLowerCase() || '';
          if (val.includes('depot') || val.includes('unit') || val.includes('code') || val === 'name') {
            // We just need a column to group by, preferably Depot Name or Unit Code
            // If we find 'name' or 'depot' we prefer that. If we find 'unit', we take it.
            if (depotNameIdx === -1 || val.includes('name') || val.includes('depot')) {
               depotNameIdx = colNumber;
            }
          }
        });

        let hasDepotCol = depotNameIdx !== -1;

        sheet.eachRow((row, rowNumber) => {
          if (rowNumber <= headerRowIdx) return; // skip header and above
          
          let hasData = false;
          row.eachCell((cell) => {
            if (cell.value !== null && cell.value !== undefined && cell.value !== '') hasData = true;
          });
          if (!hasData) return;

          let depotName = '';
          if (hasDepotCol) {
             depotName = row.getCell(depotNameIdx).value?.toString() || '';
          }
          if (!depotName || depotName.trim() === '' || depotName === 'Unknown') {
             // If there's no depot column, assume the sheet name is the depot name
             depotName = sheet.name;
          }
          if (!depotName || depotName === 'Unknown' || depotName.trim() === '') return;

          const rowData: Record<string, any> = {};
          row.eachCell((cell, colNumber) => {
            const rawHeader = headerRow.getCell(colNumber).value;
            let headerStr = '';
            if (rawHeader && typeof rawHeader === 'object' && 'richText' in (rawHeader as any)) {
              headerStr = (rawHeader as any).richText.map((t: any) => t.text).join('');
            } else if (rawHeader && typeof rawHeader === 'object' && 'result' in (rawHeader as any)) {
              headerStr = (rawHeader as any).result?.toString() || `Col${colNumber}`;
            } else {
              headerStr = rawHeader?.toString() || `Col${colNumber}`;
            }

            let cellVal: any = cell.value;
            if (cellVal && typeof cellVal === 'object' && 'richText' in cellVal) {
              cellVal = cellVal.richText.map((t: any) => t.text).join('');
            } else if (cellVal && typeof cellVal === 'object' && 'result' in cellVal) {
              let res = cellVal.result;
              if (res instanceof Date) {
                cellVal = `${res.getUTCDate().toString().padStart(2, '0')}-${(res.getUTCMonth()+1).toString().padStart(2, '0')}-${res.getUTCFullYear()}`;
              } else if (res !== null && res !== undefined) {
                cellVal = res.toString();
              } else {
                cellVal = '';
              }
            } else if (cellVal && typeof cellVal === 'object' && cellVal instanceof Date) {
              cellVal = `${cellVal.getUTCDate().toString().padStart(2, '0')}-${(cellVal.getUTCMonth()+1).toString().padStart(2, '0')}-${cellVal.getUTCFullYear()}`;
            } else if (cellVal !== null && cellVal !== undefined) {
              cellVal = cellVal.toString();
            } else {
              cellVal = '';
            }

            rowData[headerStr.trim()] = cellVal;
          });

          // basic validation to ensure it's a real row (at least 2 columns filled)
          if (Object.keys(rowData).length < 2) return;

          if (!groups[depotName]) {
            groups[depotName] = { depotName, category: cat, records: [] };
          } else {
            // If the same depot has entries across different sheets, append the category if not present
            if (!groups[depotName].category.includes(cat)) {
               groups[depotName].category += `, ${cat}`;
            }
          }
          groups[depotName].records.push(rowData);
        });
      });

      if (Object.keys(groups).length === 0) {
        setError('No valid depot data found in the provided Excel file. Ensure it contains a Depot Name or Depot Code column.');
      } else {
        setDepotGroups(groups);
      }
    } catch (err: any) {
      console.error(err);
      setError(`Failed to parse Excel file: ${err.message}`);
    } finally {
      setIsLoading(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const generatePDFs = async () => {
    setIsLoading(true);
    try {
      const zip = new JSZip();
      
      for (const [depotName, data] of Object.entries<DepotData>(depotGroups)) {
        const doc = new jsPDF();
        
        // Extract Date, Employees, Amount
        const recordsByDay = new Map<number, { emp: number, amt: number }>();
        let totalEmp = 0;
        let totalAmt = 0;
        
        let unit = depotName;
        let name = depotName;
        let codeStr = '';
        
        let reportMonth = 1; // 1-indexed
        let reportYear = 2025;
        
        data.records.forEach(record => {
          const getExactOrIncludes = (possibleKeys: string[]) => {
            for (const pk of possibleKeys) {
               const exact = Object.keys(record).find(k => k.trim().toLowerCase() === pk.toLowerCase());
               if (exact) return record[exact];
            }
            for (const pk of possibleKeys) {
               const includes = Object.keys(record).find(k => {
                  const kl = k.toLowerCase();
                  if (kl.includes('sl') || kl.includes('serial')) return false;
                  if (pk.toLowerCase() === 'no' && (kl.includes('name') || kl.includes('depot') || kl.includes('unit') || kl.includes('code'))) return false;
                  return kl.includes(pk.toLowerCase());
               });
               if (includes) return record[includes];
            }
            return '';
          };
          
          let dateStr = getExactOrIncludes(['Date', 'Txn', 'Day']);
          let empStr = getExactOrIncludes(['Employees', 'No.', 'No', 'Number', 'Count', 'Employee']);
          let amtStr = getExactOrIncludes(['Audited Amount', 'Amount', 'Amnt', 'Consolidated Amount']);
          
          if (dateStr) {
            let day = 0;
            let m = reportMonth;
            let y = reportYear;
            let isValid = false;
            
            const dStr = dateStr.toString().trim();
            if (dStr.length === 8 && /^\d+$/.test(dStr)) {
               if (dStr.startsWith('19') || dStr.startsWith('20')) {
                   y = parseInt(dStr.substring(0, 4), 10);
                   m = parseInt(dStr.substring(4, 6), 10);
                   day = parseInt(dStr.substring(6, 8), 10);
               } else {
                   day = parseInt(dStr.substring(0, 2), 10);
                   m = parseInt(dStr.substring(2, 4), 10);
                   y = parseInt(dStr.substring(4, 8), 10);
               }
               isValid = true;
            } else if (!isNaN(Number(dStr)) && Number(dStr) > 30000 && Number(dStr) < 60000) {
               // Excel Serial Date
               const excelDate = Number(dStr);
               const d = new Date((excelDate - (25567 + 2)) * 86400 * 1000);
               day = d.getDate();
               m = d.getMonth() + 1;
               y = d.getFullYear();
               isValid = true;
            } else {
              const parts = dStr.split(/[/-]/);
              if (parts.length >= 3) {
                 day = parseInt(parts[0], 10);
                 m = parseInt(parts[1], 10);
                 if (parts[2].length === 2) y = 2000 + parseInt(parts[2], 10);
                 else y = parseInt(parts[2], 10);
                 isValid = true;
              } else {
                const d = new Date(dStr);
                if (!isNaN(d.getTime())) {
                  day = d.getDate();
                  m = d.getMonth() + 1;
                  y = d.getFullYear();
                  isValid = true;
                } else if (/^\d+$/.test(dStr)) {
                   const parsedDay = parseInt(dStr, 10);
                   if (parsedDay >= 1 && parsedDay <= 31) {
                      day = parsedDay;
                      isValid = true;
                   }
                }
              }
            }
            
            if (isValid && day >= 1 && day <= 31) {
              reportMonth = m;
              reportYear = y;
              
              const cleanEmp = empStr.toString().replace(/[^\d.-]/g, '');
              const cleanAmt = amtStr.toString().replace(/[^\d.-]/g, '');
              const emp = parseInt(cleanEmp, 10) || 0;
              const amt = parseFloat(cleanAmt) || 0;
              
              // Only update if not already set or if it's accumulating? Wait, recordsByDay might have multiple entries for same day!
              // For a single unit, there should be 1 entry per day.
              const existing = recordsByDay.get(day) || { emp: 0, amt: 0 };
              recordsByDay.set(day, { 
                 emp: existing.emp + emp, 
                 amt: existing.amt + amt 
              });
              totalEmp += emp;
              totalAmt += amt;
            }
          }
          
          const cVal = getExactOrIncludes(['ID', 'Code']);
          if (cVal) codeStr = cVal.toString();
          
          const uVal = getExactOrIncludes(['Unit Code', 'Depot Code', 'Unit']);
          if (uVal) unit = uVal.toString();
          
          const nameVal = getExactOrIncludes(['Depot Name', 'Name']);
          if (nameVal && !nameVal.toString().toLowerCase().includes('file')) name = nameVal.toString();
        });

        // If unit and name are still the same as depotName (which might be sheet name), 
        // try to extract from the uploaded file's metadata if we can? We only have data.records here.
        // Wait, file.name is the zip file or uploaded file. The user says "ensure the correct unit names are associated with each depot record"
        // Let's use the file name as the default if depotName is empty. We can pass file.name inside processFile.

        let pdfFileName = unit.trim();
        if (!pdfFileName || pdfFileName.toLowerCase() === 'unknown') pdfFileName = unit.trim();
        if (!pdfFileName || pdfFileName.toLowerCase() === 'unknown') pdfFileName = depotName.trim();
        if (!pdfFileName || pdfFileName.toLowerCase() === 'unknown' || pdfFileName.toLowerCase().includes('sheet')) pdfFileName = 'Consolidated';
        
        let finalUnit = unit.trim();
        let finalName = name.trim();
        if (!finalUnit || finalUnit.toLowerCase() === 'unknown') finalUnit = pdfFileName;
        if (!finalName || finalName.toLowerCase() === 'unknown') finalName = pdfFileName;

        const monthNames = ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"];
        const monthName = monthNames[reportMonth - 1] || "JANUARY";
        
        // Header
        doc.setFontSize(11);
        doc.setFont("helvetica", "bold");
        doc.text(`RECONCILIATION OF DAILY ALLOWANCE OF EMPLOYEES FOR THE MONTH OF ${monthName} ${reportYear}`, 14, 15);

        // Prepare 34 rows of the grid
        const formatNumber = (num: number) => num.toLocaleString('en-IN');
        
        const body: any[] = [];
        
        for (let i = 0; i < 17; i++) {
          const leftRow1: any[] = [];
          const leftRow2: any[] = [];
          
          const monthStr = reportMonth.toString().padStart(2, '0');
          const yearStr = reportYear.toString();
          
          // Left side (Dates 1-15, plus headers)
          if (i === 0) {
            leftRow1.push('Sl No', '', '1');
            leftRow2.push('Unit', '', finalUnit);
          } else if (i === 1) {
            leftRow1.push('Code', '', codeStr);
            leftRow2.push('Name', '', finalName);
          } else {
            const day = i - 1; // 1 to 15
            const dateStr = `${day.toString().padStart(2, '0')}/${monthStr}/${yearStr}`;
            const r = recordsByDay.get(day) || { emp: 0, amt: 0 };
            leftRow1.push({ rowSpan: 2, content: dateStr, styles: { valign: 'middle' } }, 'No.', formatNumber(r.emp));
            leftRow2.push('Amnt', formatNumber(r.amt));
          }
          
          // Right side (Dates 16-31, plus Total)
          let rightRow1: any[] = [];
          let rightRow2: any[] = [];
          
          if (i < 16) {
            const day = i + 16; // 16 to 31
            const dateStr = `${day.toString().padStart(2, '0')}/${monthStr}/${yearStr}`;
            const r = recordsByDay.get(day) || { emp: 0, amt: 0 };
            rightRow1.push({ rowSpan: 2, content: dateStr, styles: { valign: 'middle' } }, 'No.', formatNumber(r.emp));
            rightRow2.push('Amnt', formatNumber(r.amt));
          } else {
            // Total
            rightRow1.push({ rowSpan: 2, content: 'Total', styles: { valign: 'middle', fontStyle: 'bold' } }, 'No.', { content: formatNumber(totalEmp), styles: { fontStyle: 'bold' } });
            rightRow2.push('Amount', { content: formatNumber(totalAmt), styles: { fontStyle: 'bold' } });
          }
          
          body.push([...leftRow1, ...rightRow1]);
          // For the second row in the span, it only has 2 columns for left and 2 columns for right, because the first column is spanned!
          // Wait, if leftRow1 has a rowspan, leftRow2 shouldn't push a placeholder for the first column. It just pushes the remaining columns.
          // BUT if i=0 or i=1, leftRow1 doesn't have rowspan! So leftRow2 has 3 columns.
          // Wait, let's look at i=0. leftRow1: Sl No, '', '1'. leftRow2 is pushed as a SEPARATE row!
          // Oh, I am generating 2 rows per loop iteration! Total 34 rows.
          if (i === 0 || i === 1) {
             body.push([...leftRow2, ...rightRow2]);
          } else {
             body.push([...leftRow2, ...rightRow2]);
          }
        }

        autoTable(doc, {
          startY: 20,
          body: body,
          theme: 'grid',
          styles: { fontSize: 10, cellPadding: 1, textColor: [0, 0, 0], lineColor: [0, 0, 0], lineWidth: 0.1 },
          columnStyles: {
             0: { fontStyle: 'bold', cellWidth: 30 },
             1: { fontStyle: 'bold', cellWidth: 15 },
             2: { halign: 'right', cellWidth: 25 },
             3: { fontStyle: 'bold', cellWidth: 30 },
             4: { fontStyle: 'bold', cellWidth: 15 },
             5: { halign: 'right', cellWidth: 25 }
          }
        });

        // Add declarations
        const finalY = (doc as any).lastAutoTable.finalY || 100;
        doc.setFontSize(10);
        doc.setFont("helvetica", "bold");
        doc.text('DECLARATION :', 14, finalY + 10);
        
        doc.setFont("helvetica", "normal");
        doc.text('Office Seal (Unit Office)', 105, finalY + 50, { align: 'center' });

        const pdfArrayBuffer = doc.output('arraybuffer');
        zip.file(`${pdfFileName}.pdf`, pdfArrayBuffer);
      }

      const zipBlob = await zip.generateAsync({ type: 'blob' });
      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `Depot_PDFs.zip`;
      a.click();
      URL.revokeObjectURL(url);
    } catch (err: any) {
      console.error(err);
      setError(`Failed to generate PDFs: ${err.message}`);
    } finally {
      setIsLoading(false);
    }
  };

  const resetState = () => {
    setDepotGroups({});
    setError(null);
  };

  return (
    <div className="w-full max-w-4xl mx-auto py-8">
      <div className="mb-8">
        <h2 className="text-2xl font-bold text-slate-950">PDF Report Generator</h2>
        <p className="text-sm text-slate-700 mt-1">Upload a consolidated Excel file to generate individual PDF reports for each depot.</p>
      </div>

      {Object.keys(depotGroups).length === 0 ? (
        <div 
          className={`border-2 border-dashed rounded-2xl p-12 text-center transition-all ${
            isDragging ? 'border-indigo-500 bg-indigo-50/50' : 'border-slate-300 bg-white hover:border-indigo-400 hover:bg-slate-50/50'
          }`}
          onDragEnter={handleDrag}
          onDragOver={handleDrag}
          onDragLeave={handleDrag}
          onDrop={handleDrop}
          onClick={() => fileInputRef.current?.click()}
        >
          <input
            type="file"
            ref={fileInputRef}
            onChange={handleFileSelect}
            accept=".xlsx,.csv"
            className="hidden"
          />
          <div className="flex flex-col items-center justify-center cursor-pointer">
            {isLoading ? (
              <Loader2 className="w-12 h-12 text-indigo-500 animate-spin mb-4" />
            ) : (
              <div className="w-16 h-16 rounded-full bg-indigo-50 flex items-center justify-center mb-4">
                <Upload className="w-8 h-8 text-indigo-500" />
              </div>
            )}
            <h3 className="text-lg font-semibold text-slate-700 mb-1">
              {isLoading ? 'Processing File...' : 'Upload Consolidated Data'}
            </h3>
            <p className="text-sm text-slate-700">
              Drag & drop your .xlsx or .csv file here, or click to browse
            </p>
          </div>
        </div>
      ) : (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm p-8 text-center animate-fadeIn">
          <div className="w-16 h-16 rounded-full bg-green-50 flex items-center justify-center mb-4 mx-auto">
            <FileText className="w-8 h-8 text-green-600" />
          </div>
          <h3 className="text-xl font-bold text-slate-950 mb-2">Ready to Generate PDFs</h3>
          <p className="text-sm text-slate-800 mb-8">
            Successfully extracted data for <span className="font-bold text-indigo-600">{Object.keys(depotGroups).length}</span> depots.
          </p>
          
          <div className="flex justify-center gap-4">
            <button
              onClick={resetState}
              className="px-5 py-2.5 rounded-xl border border-slate-200 text-sm font-semibold text-slate-800 hover:bg-slate-50 transition-colors flex items-center gap-2"
            >
              <RefreshCw className="w-4 h-4" />
              Upload Another
            </button>
            <button
              onClick={generatePDFs}
              disabled={isLoading}
              className="px-5 py-2.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors flex items-center gap-2 shadow-sm disabled:opacity-70 disabled:cursor-not-allowed"
            >
              {isLoading ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <FileDown className="w-4 h-4" />
              )}
              {isLoading ? 'Generating PDFs...' : 'Download PDFs (ZIP)'}
            </button>
          </div>
        </div>
      )}

      {error && (
        <div className="mt-6 p-4 rounded-xl bg-rose-50 border border-rose-200 flex items-start gap-3 text-rose-700 animate-fadeIn">
          <AlertCircle className="w-5 h-5 text-rose-500 shrink-0 mt-0.5" />
          <p className="text-sm font-medium">{error}</p>
        </div>
      )}
    </div>
  );
}
