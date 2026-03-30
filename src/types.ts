export interface DataRow {
  [key: string]: any;
}

export interface ColumnMetadata {
  name: string;
  type: 'number' | 'string' | 'date' | 'boolean';
  isUnique: boolean;
  sampleValues: any[];
}

export interface DashboardState {
  data: DataRow[];
  columns: ColumnMetadata[];
  fileName: string;
}
