import { Injectable } from '@angular/core';
import * as XLSX from 'xlsx';

export interface ExcelValidationError {
  row: number;         // Exact 1-based Excel row number (e.g., Row 3)
  colLetter: string;   // Excel column letter (e.g., "B")
  columnName: string;  // Exact header name from Row 1
  value: string;
  message: string;
}

export interface ExcelValidationResult {
  isValid: boolean;
  totalRowsChecked: number;
  errors: ExcelValidationError[];
}

export interface ExcelColumnRule {
  columnName: string;
  required?: boolean;
  minLength?: number;
  maxLength?: number;
  pattern?: RegExp;
  patternMessage?: string;
  custom?: (value: string, rowData: Record<string, string>) => string | null;
}

export const IIB_VALIDATION_RULES: ExcelColumnRule[] = [
  {
    columnName: 'Vehicle Registration No',
    required: true,
    // "more than 5" -> minimum 6 characters (throws error if length is <= 5).
    // Change to 5 if 5 characters should be accepted and only < 5 should fail.
    minLength: 6,
  },

  // --- Ready-to-uncomment rules from Row 2 notes in iib_upload_format.xls ---
  // {
  //   columnName: 'Vehicle Chassis No',
  //   custom: (value, row) => {
  //     const regNo = (row['Vehicle Registration No'] || '').trim();
  //     if (!regNo && !value) {
  //       return 'Either Vehicle Registration No or Vehicle Chassis No is mandatory.';
  //     }
  //     if (value && value.length < 17) {
  //       return `Vehicle Chassis No must be at least 17 digits/characters (found ${value.length}).`;
  //     }
  //     return null;
  //   },
  // },
  // {
  //   columnName: 'Purpose Remarks',
  //   required: true,
  // },
  // {
  //   columnName: 'Fleet User Remarks',
  //   custom: (value, row) => {
  //     const purpose = (row['Purpose Remarks'] || '').trim().toLowerCase();
  //     if (purpose === 'fleet' && !value) {
  //       return 'Fleet User Remarks is mandatory when Purpose Remarks is "Fleet".';
  //     }
  //     return null;
  //   },
  // },
];

@Injectable({
  providedIn: 'root',
})
export class IibExcelValidatorService {
  async validateFile(file: File): Promise<ExcelValidationResult> {
    const errors: ExcelValidationError[] = [];

    // 1. Check file extension (.xls or .xlsx)
    const lowerName = file.name.toLowerCase();
    if (!lowerName.endsWith('.xls') && !lowerName.endsWith('.xlsx')) {
      return {
        isValid: false,
        totalRowsChecked: 0,
        errors: [
          {
            row: 0,
            colLetter: '-',
            columnName: 'File',
            value: file.name,
            message: 'Invalid file format. Please upload an .xls or .xlsx Excel file.',
          },
        ],
      };
    }

    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array' });

    const firstSheetName = workbook.SheetNames[0];
    if (!firstSheetName) {
      return {
        isValid: false,
        totalRowsChecked: 0,
        errors: [
          {
            row: 0,
            colLetter: '-',
            columnName: 'File',
            value: file.name,
            message: 'Excel workbook contains no sheets.',
          },
        ],
      };
    }

    const sheet = workbook.Sheets[firstSheetName];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
    });

    if (rows.length <= 1) {
      return {
        isValid: false,
        totalRowsChecked: 0,
        errors: [
          {
            row: 1,
            colLetter: '-',
            columnName: 'File',
            value: '',
            message: 'Uploaded Excel file has no data rows.',
          },
        ],
      };
    }

    // 2. Map Row 1 headers (case-insensitive) -> 0-based column index
    const headers = rows[0].map((cell) => String(cell ?? '').trim());
    const headerIndexMap = new Map<string, number>();
    headers.forEach((header, idx) => {
      headerIndexMap.set(header.toLowerCase(), idx);
    });

    // Verify all ruled columns exist in Row 1
    for (const rule of IIB_VALIDATION_RULES) {
      if (!headerIndexMap.has(rule.columnName.toLowerCase())) {
        errors.push({
          row: 1,
          colLetter: '-',
          columnName: rule.columnName,
          value: '',
          message: `Missing required column header "${rule.columnName}" in Row 1.`,
        });
      }
    }

    if (errors.length > 0) {
      return { isValid: false, totalRowsChecked: 0, errors };
    }

    // 3. Detect if Row 2 (array index 1) is the template instruction row from iib_upload_format.xls
    const startIndex = this.isTemplateInstructionRow(rows[1], headerIndexMap) ? 2 : 1;

    let checkedCount = 0;

    for (let r = startIndex; r < rows.length; r++) {
      const currentRow = rows[r];
      const excelRowNumber = r + 1; // 1-based Excel row

      // Skip completely empty rows
      if (currentRow.every((cell) => String(cell ?? '').trim() === '')) {
        continue;
      }

      checkedCount++;

      // Build row object for cross-column rules
      const rowData: Record<string, string> = {};
      headers.forEach((h, idx) => {
        rowData[h] = String(currentRow[idx] ?? '').trim();
      });

      for (const rule of IIB_VALIDATION_RULES) {
        const colIdx = headerIndexMap.get(rule.columnName.toLowerCase())!;
        const colLetter = this.toExcelColumnLetter(colIdx);
        const value = String(currentRow[colIdx] ?? '').trim();

        if (rule.required && value === '') {
          errors.push({
            row: excelRowNumber,
            colLetter,
            columnName: rule.columnName,
            value: '(empty)',
            message: `${rule.columnName} is required.`,
          });
          continue;
        }

        if (value === '') continue;

        if (rule.minLength !== undefined && value.length < rule.minLength) {
          errors.push({
            row: excelRowNumber,
            colLetter,
            columnName: rule.columnName,
            value,
            message: `${rule.columnName} must be more than 5 characters (found ${value.length}).`,
          });
        }

        if (rule.maxLength !== undefined && value.length > rule.maxLength) {
          errors.push({
            row: excelRowNumber,
            colLetter,
            columnName: rule.columnName,
            value,
            message: `${rule.columnName} must be at most ${rule.maxLength} characters (found ${value.length}).`,
          });
        }

        if (rule.pattern && !rule.pattern.test(value)) {
          errors.push({
            row: excelRowNumber,
            colLetter,
            columnName: rule.columnName,
            value,
            message: rule.patternMessage ?? `Invalid ${rule.columnName} format.`,
          });
        }

        if (rule.custom) {
          const customError = rule.custom(value, rowData);
          if (customError) {
            errors.push({
              row: excelRowNumber,
              colLetter,
              columnName: rule.columnName,
              value,
              message: customError,
            });
          }
        }
      }
    }

    if (checkedCount === 0 && errors.length === 0) {
      errors.push({
        row: startIndex + 1,
        colLetter: '-',
        columnName: 'File',
        value: '',
        message: 'No data rows found in the uploaded template.',
      });
    }

    return {
      isValid: errors.length === 0,
      totalRowsChecked: checkedCount,
      errors,
    };
  }

  private isTemplateInstructionRow(
    row: unknown[],
    headerIndexMap: Map<string, number>
  ): boolean {
    if (!row) return false;
    const regColIdx = headerIndexMap.get('vehicle registration no');
    const engineColIdx = headerIndexMap.get('vehicle engine no');

    const regHint = regColIdx !== undefined ? String(row[regColIdx] ?? '').toLowerCase() : '';
    const engineHint = engineColIdx !== undefined ? String(row[engineColIdx] ?? '').toLowerCase() : '';

    return (
      regHint.includes('registration number or chassis') ||
      engineHint.trim() === 'non mandatory'
    );
  }

  private toExcelColumnLetter(index: number): string {
    let letter = '';
    let n = index;
    while (n >= 0) {
      letter = String.fromCharCode((n % 26) + 65) + letter;
      n = Math.floor(n / 26) - 1;
    }
    return letter;
  }
}
