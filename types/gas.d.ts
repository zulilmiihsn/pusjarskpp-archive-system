/// <reference types="google-apps-script/apis/drive_v3" />
/// <reference types="google-apps-script/apis/sheets_v4" />

interface Error {
  accessCheck?: string;
  errorCode?: string;
  code?: string;
  statusCode?: number;
  serverMayStillBeRunning?: boolean;
}

interface PortalIdentity {
  accountId?: string;
  username: string;
  role: string;
  displayName?: string;
}
interface PortalSession extends PortalIdentity {
  expiresAt: number;
  loggedInAt?: string;
  sessionId?: string;
}
interface AuthPayload {
  username?: string;
  password?: string;
  _sessionId?: string;
}
interface LoginMetrics {
  readAccountsMs: number;
  accountRows: number;
  hashVersion: string;
  verifyPasswordMs: number;
}
interface ArchiveActivity {
  folder_no?: string | number;
  id?: string;
  activity_id?: string;
  activity_name?: string;
  laci_no?: string | number;
  laciNo?: string | number;
  label?: string;
  year?: number | string;
  spreadsheet_file_id?: string;
  laci_folder_id?: string;
  is_active?: boolean | string;
  sort_order?: number | string;
  defaultSubActivities?: string[];
  spreadsheetBySubActivity?: boolean;
  spreadsheetGroups?: string[];
  hasRekapSheet?: boolean;
}
interface ArchiveSubActivity extends ArchiveActivity {
  sub_activity_id?: string;
  sub_activity_name?: string;
  parent_folder_name?: string;
  formal_archive_name?: string;
  folder_id?: string;
  no_folder?: string | number;
  target_sheet_name?: string;
  local_sort_order?: number | string;
  _observed_archive_number?: number | string;
  mapping_status?: string;
  mapping_note?: string;
  rekap_row_number?: number | string;
}
interface ArchiveMetadata {
  uraian_informasi_item?: string;
  nomor_item_arsip?: string | number;
  no_berkas?: string | number;
  no_laci?: string | number;
  no_folder?: string | number;
  no_filing_cabinet?: string | number;
  _no_filing_cabinet_path?: string;
  _no_filing_cabinet_url?: string;
  _no_laci_path?: string;
  _no_laci_url?: string;
  satuan?: string;
  tingkat_perkembangan?: string;
  jumlah?: string | number;
  jenis_naskah?: string;
  klasifikasi_akses?: string;
  lokasi_simpan?: string;
  nomor_surat?: string;
  kepada?: string;
  dari?: string;
  _nomor_item_arsip_mode?: string;
}
interface ArchiveAssignment {
  activity: ArchiveActivity;
  subActivity: ArchiveSubActivity;
  year: number | string;
  activityId: string;
  subActivityId: string;
  localSortOrder: number;
  globalNumber?: number;
  isActive: boolean;
  rekapRowNumber?: number;
}
interface ArchiveNumberPlan {
  assignments: ArchiveAssignment[];
  activeAssignments: ArchiveAssignment[];
  totalActive: number;
  activityById: Record<string, ArchiveActivity>;
  errors?: {spreadsheetId?: string; subActivityId?: string; message: string}[];
}
interface WorkspaceEntry {
  folder: GoogleAppsScript.Drive.Folder;
  groupName: string;
  subActivityId: string;
  folderPath: string;
  parentFolderId: string;
  parentFolderName: string;
  parentFolderPath: string;
}
interface WorkspaceSpreadsheetContext {
  defaultSpreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet;
  byGroup: Record<string, GoogleAppsScript.Spreadsheet.Spreadsheet>;
}
