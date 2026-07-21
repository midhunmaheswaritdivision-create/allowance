/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { Category, FileData, DEPOT_CODE_MAPPING } from '../types';

/**
 * Parses a single text file's name and content to build a FileData record.
 */
export function parseFile(filename: string, content: string): FileData {
  const lines = content.split(/\r?\n/);
  
  // Find non-empty lines to ensure we don't count empty files
  const activeLines = lines.map(l => l.trim()).filter(l => l.length > 0);
  
  if (activeLines.length === 0) {
    throw new Error('File is empty or contains no content');
  }

  // Parse first line for consolidated amount
  const firstLine = activeLines[0];
  const firstLineParts = firstLine.split('#');
  let consolidatedAmount: number | null = null;
  
  if (firstLineParts.length >= 5) {
    const amtStr = firstLineParts[3].trim();
    const parsed = parseFloat(amtStr);
    if (!isNaN(parsed)) {
      consolidatedAmount = parsed;
    }
  }

  let auditedAmount = 0;
  let employeeCount = 0;

  // Process only non-empty lines after the first line
  for (let i = 1; i < activeLines.length; i++) {
    const line = activeLines[i];
    const parts = line.split('#');
    if (parts.length >= 6) {
      const amtStr = parts[4].trim();
      const amount = parseFloat(amtStr);
      if (!isNaN(amount)) {
        auditedAmount += amount;
        employeeCount++;
      }
    }
  }

  // Extract depot name and date from filename
  // filename is like: 20260720_VLD_something.txt
  const depotRaw = filename.length > 12 ? filename.substring(9, 12) : '';
  const date = filename.length >= 8 ? filename.substring(0, 8) : '';
  
  // Map raw depot to standardized depot
  const depotUpper = depotRaw.toUpperCase();
  const depotName = DEPOT_CODE_MAPPING[depotUpper] || depotUpper || 'UNKNOWN';

  // Categorize filename
  let category: Category;
  if (filename.includes('_KSWIFT_')) {
    category = 'Chalo Swift';
  } else if (filename.includes('_KURTC_')) {
    category = 'KURTC';
  } else if (filename.endsWith('_bankallowances.txt') && filename.split('_').length === 3) {
    category = 'KSRTC';
  } else {
    category = 'Chalo';
  }

  // Check if audited and consolidated amount matches
  // If consolidated is null, it's a mismatch if auditedAmount is not 0, or we can consider it matching/mismatched depending on business rules
  // The python code highlights when they are both not None and not equal:
  // "if consolidated_amount is not None and audited_amount is not None and consolidated_amount != audited_amount:"
  // In our code we can do:
  const hasMismatch = consolidatedAmount !== null && consolidatedAmount !== auditedAmount;

  return {
    id: Math.random().toString(36).substring(2, 9),
    fileName: filename,
    depotName,
    date: date || 'UNKNOWN',
    employeeCount,
    consolidatedAmount,
    auditedAmount: Math.round(auditedAmount * 100) / 100, // round to 2 decimals
    category,
    hasMismatch,
    content,
    linesCount: activeLines.length
  };
}

/**
 * Groups raw files into a structured object indexed by date and category
 */
export function groupFilesByDateAndCategory(files: FileData[]): Record<string, Record<Category, FileData[]>> {
  const result: Record<string, Record<Category, FileData[]>> = {};

  for (const file of files) {
    const d = file.date;
    if (!result[d]) {
      result[d] = {
        'KSRTC': [],
        'Chalo': [],
        'Chalo Swift': [],
        'KURTC': []
      };
    }
    result[d][file.category].push(file);
  }

  return result;
}
