export interface DrugData {
  id: string;
  hospitalCode: string;
  drugName: string;
  firstDayArea: string;
  udArea: string;
  stockArea: string;
}

export interface ExcelColumnMapping {
  hospitalCode: string[];
  drugName: string[];
  firstDayArea: string[];
  udArea: string[];
  stockArea: string[];
}