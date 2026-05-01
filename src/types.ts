export interface FinancialData {
  year: string;
  revenue: number;
  cogs: number;
  inventory: number;
  accountsReceivable: number;
  accountsPayable: number;
  netIncome: number;
  totalAssets: number;
  sgae: number;
}

export interface SCMIndicators {
  doi: number;
  dso: number;
  dpo: number;
  c2c: number;
  assetTurnover: number;
  roa: number;
  cogsRatio: number;
  sgaeRatio: number;
}
