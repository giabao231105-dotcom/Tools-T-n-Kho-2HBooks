export interface ComboComponent {
  sku: string;
  qty: number;
}

export type ProductType = 'Lẻ' | 'Combo';

export interface SuccessRow {
  name: string;
  typeLabel: ProductType;
  sku: string; // SKU or list of component SKUs
  oldHn: number;
  newHn: number;
  oldHcm: number;
  newHcm: number;
  componentsDetails?: string; // Details on calculations for combo components
}

export interface IgnoredRow {
  name: string;
  oldHn: number;
  oldHcm: number;
  reason?: string;
}

export interface NotFoundRow {
  name: string;
  sku: string;
  typeLabel: ProductType;
  oldHn: number;
  oldHcm: number;
  warning: string;
}

export interface AppState {
  shopeeRaw: Uint8Array | null;
  shopeeFileName: string;
  inventoryMapHN: Map<string, number>;
  inventoryMapHCM: Map<string, number>;
  comboMap: Map<string, ComboComponent[]>; // searchKey (Mã phân loại) -> ComboComponent[]
  filesLoaded: {
    shopee: boolean;
    inventory: boolean;
    combo: boolean;
  };
  inventoryFileCount: number;
  comboFileCount: number;
  finalBlobUrl: string | null;
  finalFileName: string;
  stats: {
    totalRows: number;
    hnMatched: number;
    hcmMatched: number;
    unmatched: number;
  };
  successRows: SuccessRow[];
  ignoredRows: IgnoredRow[];
  notFoundRows: NotFoundRow[];
}
