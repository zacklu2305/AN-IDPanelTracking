export interface RecordPayload {
  Date: string;
  'Color name': string;
  Buyer: string;
  Customer: string;
  CTS: string;
  'Quantity (pcs)': number;
  'Set samples': string;
  Tracking: string;
  Categories: string;
  'Color Origin': string;
  Remark: string;
}

export interface ColorRecord extends RecordPayload {
  ID: string;
}

export type HelperKey =
  | 'Buyer'
  | 'Customer'
  | 'CTS'
  | 'Tracking'
  | 'Categories'
  | 'Color Origin';

export type HelperLists = Record<HelperKey, string[]>;

export interface ApiBaseResponse {
  status: 'success' | 'error';
  message?: string;
  needLogin?: boolean;
}

export interface GetDataResponse extends ApiBaseResponse {
  records?: ColorRecord[];
  helper?: Partial<HelperLists>;
}

export interface RequestTokenResponse extends ApiBaseResponse {
  sent?: boolean;
  expiresIn?: number;
  resendIn?: number;
}

export interface VerifyTokenResponse extends ApiBaseResponse {
  session?: string;
  email?: string;
}

export interface PingResponse extends ApiBaseResponse {
  email?: string;
}

export interface MutateRecordResponse extends ApiBaseResponse {
  record?: ColorRecord;
  unchanged?: boolean;
  binIds?: string[];
}

export interface DeleteRecordResponse extends ApiBaseResponse {
  id?: string;
  binIds?: string[];
}

export interface DeleteManyResponse extends ApiBaseResponse {
  deleted?: string[];
  missing?: string[];
  binIds?: string[];
}

export interface BinItem {
  'Bin ID': string;
  'Binned At': string;
  'Binned By': string;
  Reason: string;
  'Expires At': string;
  ID: string;
  Date: string;
  'Color name': string;
  Buyer: string;
  Customer: string;
  CTS: string;
  'Quantity (pcs)': number | string;
  'Set samples': string;
  Tracking: string;
  Categories: string;
  'Color Origin': string;
  Remark: string;
  'Updated By': string;
  'Updated At': string;
  daysLeft: number;
}

export interface GetBinResponse extends ApiBaseResponse {
  items?: BinItem[];
  retentionDays?: number;
}

export interface RestoreResponse extends ApiBaseResponse {
  restored?: string[];
  replaced?: string[];
  missing?: string[];
}

export interface BinDeleteResponse extends ApiBaseResponse {
  deleted?: string[];
  missing?: string[];
}

export interface UploadRecordPayload extends RecordPayload {
  _row: number;
}

export interface AddBatchResponse extends ApiBaseResponse {
  count?: number;
  firstId?: string;
  lastId?: string;
}

export interface AuthState {
  session: string | null;
  email: string | null;
}

export interface PptxSelection {
  rateByMonth: boolean;
  copyAndDevelop: boolean;
  ytdStatus: boolean;
  top10Matching: boolean;
  top10Commercial: boolean;
  rejectTable: boolean;
}
