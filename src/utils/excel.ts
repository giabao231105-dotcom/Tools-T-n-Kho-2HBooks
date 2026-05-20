import * as XLSX from 'xlsx';
import { ComboComponent, SuccessRow, NotFoundRow, IgnoredRow, AppState } from '../types';

export function cleanValue(val: any): string {
  if (val === undefined || val === null) return '';
  let str = String(val).trim();
  if (str.startsWith('="') && str.endsWith('"')) str = str.substring(2, str.length - 1);
  if (str.startsWith('"') && str.endsWith('"')) str = str.substring(1, str.length - 1);
  if (str.startsWith("'")) str = str.substring(1);
  str = str.replace(/\.0$/, '').trim();
  if (/[eE]\+/.test(str) && !isNaN(Number(str))) {
    str = Number(str).toLocaleString('fullwide', { useGrouping: false });
  }
  return str;
}

export function readFileAsArrayBuffer(file: File): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      if (e.target?.result) {
        resolve(new Uint8Array(e.target.result as ArrayBuffer));
      } else {
        reject(new Error('Cannot read file'));
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
}

export async function parseMultiInventoryToMaps(
  buffer: Uint8Array,
  fileName: string
): Promise<{ hnData: Map<string, number>; hcmData: Map<string, number> }> {
  const workbook = XLSX.read(buffer, { type: 'array' });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json<any[]>(sheet, { header: 1, defval: "" });
  
  const hnData = new Map<string, number>();
  const hcmData = new Map<string, number>();

  let skuCol = -1;
  let hnCol = -1;
  let hcmCol = -1;
  let genericCol = -1;
  let startRow = -1;

  const isHNFile = /hn|hà nội|ha noi|hanoi/i.test(fileName);
  const isHCMFile = /sg|hcm|hồ chí minh|ho chi minh|saigon|sai gon/i.test(fileName);

  for (let i = 0; i < Math.min(20, data.length); i++) {
    const row = data[i] as any[];
    if (!row) continue;
    for (let j = 0; j < row.length; j++) {
      const cellVal = cleanValue(row[j]).toLowerCase();
      if (cellVal === 'mã sku' || cellVal === 'mã hàng' || cellVal === 'sku/mã hàng' || cellVal === 'sku' || cellVal === 'mã') {
        skuCol = j;
      }
      if (cellVal === 'tồn hn' || cellVal === 'tồn hà nội' || cellVal === 'kho hà nội' || cellVal === 'hà nội') {
        hnCol = j;
      }
      if (cellVal === 'tồn sg' || cellVal === 'tồn hcm' || cellVal === 'tồn hồ chí minh' || cellVal === 'kho hcm' || cellVal === 'kho sg' || cellVal === 'hcm' || cellVal === 'sài gòn' || cellVal === 'sg') {
        hcmCol = j;
      }
      if (cellVal === 'số lượng' || cellVal === 'tồn cuối kỳ' || cellVal === 'số lượng tồn' || cellVal === 'tồn' || cellVal === 'tồn kho' || cellVal === 'sẵn sàng bán') {
        genericCol = j;
      }
    }
    if (skuCol !== -1) {
      startRow = i + 1;
      if (hnCol === -1 && hcmCol === -1 && genericCol === -1 && i + 1 < data.length) {
        const nextRow = data[i + 1] as any[];
        if (nextRow) {
          for (let k = 0; k < nextRow.length; k++) {
            const cellVal = cleanValue(nextRow[k]).toLowerCase();
            if (cellVal === 'tồn hn' || cellVal === 'tồn hà nội') hnCol = k;
            if (cellVal === 'tồn sg' || cellVal === 'tồn hcm') hcmCol = k;
            if (cellVal === 'số lượng' || cellVal === 'tồn cuối kỳ' || cellVal === 'tồn') genericCol = k;
          }
          if (hnCol !== -1 || hcmCol !== -1 || genericCol !== -1) {
            startRow = i + 2;
          }
        }
      }
      break;
    }
  }

  // Fallbacks: if no explicit warehouse columns but we have generic qty and file name hints
  if (hnCol === -1 && hcmCol === -1 && genericCol !== -1) {
    if (isHNFile) {
      hnCol = genericCol;
    } else if (isHCMFile) {
      hcmCol = genericCol;
    } else {
      // If neither matches, populate both for safety
      hnCol = genericCol;
      hcmCol = genericCol;
    }
  }

  // Ultimate defaults if absolutely undefined
  if (skuCol === -1) skuCol = 0;
  if (hnCol === -1 && hcmCol === -1) {
    genericCol = 1;
    if (isHNFile) hnCol = genericCol;
    else if (isHCMFile) hcmCol = genericCol;
    else {
      hnCol = genericCol;
      hcmCol = genericCol;
    }
  }

  if (startRow === -1) startRow = 1;

  for (let i = startRow; i < data.length; i++) {
    const row = data[i] as any[];
    if (!row || row.length <= skuCol) continue;
    
    const sku = cleanValue(row[skuCol]);
    if (!sku || sku.toLowerCase().includes('tổng cộng') || sku.toLowerCase() === 'grand total') continue;

    if (hnCol !== -1 && hnCol < row.length) {
      const qty = parseFloat(row[hnCol]);
      if (!isNaN(qty)) hnData.set(sku, qty);
    }
    if (hcmCol !== -1 && hcmCol < row.length) {
      const qty = parseFloat(row[hcmCol]);
      if (!isNaN(qty)) hcmData.set(sku, qty);
    }
  }

  return { hnData, hcmData };
}

export async function parseComboMapFromWorkbook(
  buffer: Uint8Array,
  existingMap: Map<string, ComboComponent[]>,
  emptyComboState: { counter: number }
): Promise<number> {
  const workbook = XLSX.read(buffer, { type: 'array' });
  let countAdded = 0;

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json<any[]>(sheet, { header: 1, defval: "" });
    if (data.length === 0) continue;

    let varIdCol = -1;
    let productIdCol = -1;
    let linkedSkuCol = -1;
    let qtyCol = -1;
    let startRow = -1;

    // Detect headers inside typical first 15 rows
    for (let i = 0; i < Math.min(15, data.length); i++) {
      const row = data[i] as any[];
      if (!row) continue;
      for (let j = 0; j < row.length; j++) {
        const cellVal = cleanValue(row[j]).toLowerCase();
        if (cellVal.includes('id sp shopee') || cellVal === 'id sp') productIdCol = j;
        if (cellVal.includes('mã phân loại') || cellVal === 'mã pl' || cellVal === 'mã_phân_loại') varIdCol = j;
        if (cellVal.includes('salework') || cellVal.includes('liên kết') || cellVal.includes('mã bộ phận') || cellVal.includes('mã sp liên kết sw')) {
          linkedSkuCol = j;
        }
        if (cellVal.includes('số lượng combo') || cellVal.includes('sl combo') || cellVal === 'số lượng') {
          qtyCol = j;
        }
      }
      if (varIdCol !== -1 || linkedSkuCol !== -1) {
        startRow = i + 1;
        break;
      }
    }

    // Default configuration: Column A (0) for Product ID, C (2) for Var ID, H (7) for Linked SKU, I (8) for Qty
    if (productIdCol === -1) productIdCol = 0;
    if (varIdCol === -1) varIdCol = 2;
    if (linkedSkuCol === -1) linkedSkuCol = 7; // H (8th column index is 7)
    if (qtyCol === -1) qtyCol = 8;             // I (9th column index is 8)
    if (startRow === -1) startRow = 1;

    for (let i = startRow; i < data.length; i++) {
      const row = data[i] as any[];
      if (!row || row.length === 0) continue;

      const pId = productIdCol < row.length ? cleanValue(row[productIdCol]) : '';
      const vId = varIdCol < row.length ? cleanValue(row[varIdCol]) : '';

      // Product Key identification: priority to classification code / variation ID, fallback to product ID
      const searchKey = (vId && vId !== '0') ? vId : pId;
      if (!searchKey) continue;

      let linkedSku = '';
      if (linkedSkuCol < row.length) {
        linkedSku = cleanValue(row[linkedSkuCol]);
      }

      let qty = 1;
      if (qtyCol !== -1 && qtyCol < row.length) {
        qty = parseFloat(row[qtyCol]);
        if (isNaN(qty) || qty <= 0) qty = 1;
      }

      // Requirement logic: "nếu cột H ở file salework trống thì ghi nhận là 1 combo theo số thứ tự"
      if (!linkedSku) {
        emptyComboState.counter++;
        linkedSku = `COMBO_EMPTY_${emptyComboState.counter}`;
        qty = 1;
      }

      if (!existingMap.has(searchKey)) {
        existingMap.set(searchKey, []);
      }
      existingMap.get(searchKey)!.push({ sku: linkedSku, qty });
      countAdded++;
    }
  }

  return countAdded;
}

export function processFileReconciliation(state: AppState): {
  updatedWorkbook: ArrayBuffer;
  stats: AppState['stats'];
  successRows: SuccessRow[];
  ignoredRows: IgnoredRow[];
  notFoundRows: NotFoundRow[];
} {
  if (!state.shopeeRaw) {
    throw new Error("Bạn chưa nạp file Mass Update chuẩn của Shopee.");
  }

  const workbook = XLSX.read(state.shopeeRaw, { type: 'array' });
  const worksheet = workbook.Sheets[workbook.SheetNames[0]];
  const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');

  let hnUpdates = 0;
  let hcmUpdates = 0;
  const successRows: SuccessRow[] = [];
  const ignoredRows: IgnoredRow[] = [];
  const notFoundRows: NotFoundRow[] = [];

  // Starting loop from Row 6 (0-indexed R = 6 to range.e.r)
  for (let R = 6; R <= range.e.r; ++R) {
    const pIdCell = worksheet[XLSX.utils.encode_cell({ r: R, c: 0 })];
    const nameCell = worksheet[XLSX.utils.encode_cell({ r: R, c: 1 })];
    const vIdCell = worksheet[XLSX.utils.encode_cell({ r: R, c: 2 })];
    const varNameCell = worksheet[XLSX.utils.encode_cell({ r: R, c: 3 })];
    const pSkuCell = worksheet[XLSX.utils.encode_cell({ r: R, c: 4 })]; // Column E (index 4)
    const vSkuCell = worksheet[XLSX.utils.encode_cell({ r: R, c: 5 })]; // Column F (index 5)
    const oldHnCell = worksheet[XLSX.utils.encode_cell({ r: R, c: 8 })];
    const oldHcmCell = worksheet[XLSX.utils.encode_cell({ r: R, c: 9 })];

    let prodName = nameCell ? cleanValue(nameCell.v) : 'Không rõ Tên';
    if (varNameCell && cleanValue(varNameCell.v)) {
      prodName += " - " + cleanValue(varNameCell.v);
    }

    const pId = pIdCell ? cleanValue(pIdCell.v) : '';
    const vId = vIdCell ? cleanValue(vIdCell.v) : '';
    const pSku = pSkuCell ? cleanValue(pSkuCell.v) : '';
    const vSku = vSkuCell ? cleanValue(vSkuCell.v) : '';
    const finalSku = vSku || pSku;

    const oldHn = oldHnCell ? Number(oldHnCell.v || 0) : 0;
    const oldHcm = oldHcmCell ? Number(oldHcmCell.v || 0) : 0;

    // RULE: "sản phẩm combo sẽ là những sản phẩm không có SKU ở cả cột E và F trong file mass ở bước 1"
    const isCombo = !pSku && !vSku;

    if (isCombo) {
      // ---------------- COMBO ENGINE ----------------
      // "từ đó hãy sử dụng cột mã phân loại trong file mass ở bước 1 tìm mã đó trong danh sách sản phẩm ở file sp combo ở bước 3"
      // "và bạn hãy nhóm những mã phân loại trùng nhau đã tìm được ở file sp combo ở bước 3 thành 1 nhóm và đối chiếu sang cột mã sản phẩm liên kết sw, sẽ tìm được 1 danh sách mã SKU cùng 1 mã phân loại, giờ bạn hãy sử dụng mã SKU vừa tìm được theo logic đó để tìm trong file tồn ở bước 2 sẽ ra được số lượng tồn của từng mã SKU, sau đó xem mã SKU nào có lượng tồn thấp nhất thì giá trị của 1 sản phẩm combo chính là bằng số lượng tồn của mã SKU có lượng tồn thấp nhất (trong trường hợp có 1 mã SKU trong nhóm SKU đó đối chiếu sang file tồn mà file tồn không có thì hãy gán cho nó giá trị bằng 0 và cập nhật sản phẩm combo bằng 0 luôn)"
      
      let matchedComponents: ComboComponent[] | undefined = undefined;

      // Match against the Variation ID (vId is Column C). If not found/empty, fallback to Product ID (pId)
      if (vId && vId !== '0' && state.comboMap.has(vId)) {
        matchedComponents = state.comboMap.get(vId);
      } else if (pId && pId !== '0' && state.comboMap.has(pId)) {
        matchedComponents = state.comboMap.get(pId);
      }

      if (matchedComponents && matchedComponents.length > 0) {
        let minHN = Infinity;
        let minHCM = Infinity;
        const missingSkusHN: string[] = [];
        const missingSkusHCM: string[] = [];
        const skuListDisplay: string[] = [];
        const explanationDetailsList: string[] = [];

        for (const comp of matchedComponents) {
          skuListDisplay.push(comp.sku);
          
          let sHN = 0;
          let sHCM = 0;
          const foundHN = state.inventoryMapHN.has(comp.sku);
          const foundHCM = state.inventoryMapHCM.has(comp.sku);

          if (foundHN) {
            sHN = state.inventoryMapHN.get(comp.sku)!;
          } else {
            // "trong trường hợp có 1 mã SKU trong nhóm SKU đó đối chiếu sang file tồn mà file tồn không có thì hãy gán cho nó giá trị bằng 0 và cập nhật sản phẩm combo bằng 0 luôn"
            sHN = 0;
            missingSkusHN.push(comp.sku);
          }

          if (foundHCM) {
            sHCM = state.inventoryMapHCM.get(comp.sku)!;
          } else {
            sHCM = 0;
            missingSkusHCM.push(comp.sku);
          }

          const possibleHN = Math.floor(sHN / comp.qty);
          const possibleHCM = Math.floor(sHCM / comp.qty);

          explanationDetailsList.push(`${comp.sku} (HN:${sHN}/${comp.qty}=${possibleHN}, SG:${sHCM}/${comp.qty}=${possibleHCM})`);

          if (possibleHN < minHN) minHN = possibleHN;
          if (possibleHCM < minHCM) minHCM = possibleHCM;
        }

        if (minHN === Infinity || missingSkusHN.length > 0) minHN = 0;
        if (minHCM === Infinity || missingSkusHCM.length > 0) minHCM = 0;

        // Apply changes to workbook cells (Column I (8) and Column J (9))
        worksheet[XLSX.utils.encode_cell({ r: R, c: 8 })] = { t: 'n', v: minHN };
        worksheet[XLSX.utils.encode_cell({ r: R, c: 9 })] = { t: 'n', v: minHCM };

        if (minHN !== oldHn) hnUpdates++;
        if (minHCM !== oldHcm) hcmUpdates++;

        const warnings: string[] = [];
        if (missingSkusHN.length > 0) {
          warnings.push(`HN thiếu: [${missingSkusHN.join(',')}]`);
        }
        if (missingSkusHCM.length > 0) {
          warnings.push(`SG thiếu: [${missingSkusHCM.join(',')}]`);
        }

        if (warnings.length > 0) {
          notFoundRows.push({
            name: prodName,
            sku: `Mã phân loại: ${vId || pId} (${skuListDisplay.join(', ')})`,
            typeLabel: 'Combo',
            oldHn,
            oldHcm,
            warning: `Combo thiếu mã kho con: ${warnings.join('; ')}`
          });
        } else {
          successRows.push({
            name: prodName,
            typeLabel: 'Combo',
            sku: skuListDisplay.join(', '),
            oldHn,
            newHn: minHN,
            oldHcm,
            newHcm: minHCM,
            componentsDetails: explanationDetailsList.join(' — ')
          });
        }

      } else {
        // IgnoredRow because no combo structure was configured in Step 3 file
        ignoredRows.push({
          name: prodName,
          oldHn,
          oldHcm,
          reason: `Chưa cấu hình Combo cho mã phân loại: ${vId || pId}`
        });
      }

    } else {
      // ---------------- RETAIL PRODUCT ENGINE (SINGLE) ----------------
      // "Sửa lại logic update sản phẩm lẻ như bình thường không càn dựa vào file sp combo ở bước 3"
      let isUpdated = false;
      let newHn = oldHn;
      let newHcm = oldHcm;

      if (state.inventoryMapHN.has(finalSku)) {
        newHn = Math.max(0, state.inventoryMapHN.get(finalSku)!);
        worksheet[XLSX.utils.encode_cell({ r: R, c: 8 })] = { t: 'n', v: newHn };
        if (newHn !== oldHn) hnUpdates++;
        isUpdated = true;
      }
      
      if (state.inventoryMapHCM.has(finalSku)) {
        newHcm = Math.max(0, state.inventoryMapHCM.get(finalSku)!);
        worksheet[XLSX.utils.encode_cell({ r: R, c: 9 })] = { t: 'n', v: newHcm };
        if (newHcm !== oldHcm) hcmUpdates++;
        isUpdated = true;
      }

      if (!isUpdated) {
        notFoundRows.push({
          name: prodName,
          sku: finalSku,
          typeLabel: 'Lẻ',
          oldHn,
          oldHcm,
          warning: 'Mã SKU lẻ này không tìm thấy trong cả 2 file tồn kho HN / SG'
        });
      } else {
        successRows.push({
          name: prodName,
          typeLabel: 'Lẻ',
          sku: finalSku,
          oldHn,
          newHn,
          oldHcm,
          newHcm
        });
      }
    }
  }

  const updatedWb = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });

  return {
    updatedWorkbook: updatedWb,
    stats: {
      totalRows: Math.max(0, range.e.r - 5),
      hnMatched: hnUpdates,
      hcmMatched: hcmUpdates,
      unmatched: notFoundRows.length
    },
    successRows,
    ignoredRows,
    notFoundRows
  };
}

export function exportSuccessRowsToExcel(rows: SuccessRow[]): Uint8Array {
  const data = rows.map((row) => ({
    'Tên Sản Phẩm (Đã Khớp)': row.name,
    'Phân loại': row.typeLabel,
    'Mã SKU / Liên Kết': row.sku,
    'Tồn HN (Cũ)': row.oldHn,
    'Tồn HN (Mới)': row.newHn,
    'Tồn SG (Cũ)': row.oldHcm,
    'Tồn SG (Mới)': row.newHcm,
    'Chi tiết tính toán': row.componentsDetails || ''
  }));
  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Đồng bộ thành công');
  
  worksheet['!cols'] = [
    { wch: 40 }, // Tên Sản Phẩm
    { wch: 12 }, // Phân loại
    { wch: 20 }, // Mã SKU
    { wch: 12 }, // Tồn HN cũ
    { wch: 12 }, // Tồn HN mới
    { wch: 12 }, // Tồn SG cũ
    { wch: 12 }, // Tồn SG mới
    { wch: 50 }, // Chi tiết tính toán
  ];

  return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
}

export function exportIgnoredRowsToExcel(rows: IgnoredRow[]): Uint8Array {
  const data = rows.map((row) => ({
    'Tên Sản Phẩm (Bỏ Qua)': row.name,
    'Tồn HN (Giữ Nguyên)': row.oldHn,
    'Tồn SG (Giữ Nguyên)': row.oldHcm,
    'Lý do bỏ qua / Quy tắc': row.reason || 'Chưa có quy tắc combo'
  }));
  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Sản phẩm bỏ qua');

  worksheet['!cols'] = [
    { wch: 45 }, // Tên Sản Phẩm
    { wch: 20 }, // Tồn HN cũ
    { wch: 20 }, // Tồn SG cũ
    { wch: 40 }, // Lý do
  ];

  return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
}

export function exportNotFoundRowsToExcel(rows: NotFoundRow[]): Uint8Array {
  const data = rows.map((row) => ({
    'Tên Sản Phẩm': row.name,
    'Phân loại': row.typeLabel,
    'Mã SKU / Mã lỗi': row.sku,
    'Tồn HN (Giữ nguyên)': row.oldHn,
    'Tồn SG (Giữ nguyên)': row.oldHcm,
    'Cảnh báo Lỗi chi tiết': row.warning
  }));
  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Lỗi & Thiếu Tồn');

  worksheet['!cols'] = [
    { wch: 40 }, // Tên Sản Phẩm
    { wch: 12 }, // Phân loại
    { wch: 20 }, // Mã SKU
    { wch: 20 }, // Tồn HN cũ
    { wch: 20 }, // Tồn SG cũ
    { wch: 50 }, // Cảnh báo
  ];

  return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
}
