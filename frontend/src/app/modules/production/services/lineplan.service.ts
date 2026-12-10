import { Injectable } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { Observable } from 'rxjs';
import { environment } from '../../../../environments/environment';

export interface ProcessSummary {
  styles?: number;
  rows?: number;
  dates?: number;
  filename?: string;
  availableDates?: string[];
}

export interface ProcessResponse {
  success: boolean;
  jobId: number | null;
  planId: string;
  downloadUrl: string;
  summary: ProcessSummary;
}

export interface FillActualsSummary {
  sheetsUpdated?: number;
  cellsFilled?: number;
  warnings?: number;
  sewingSummary?: {
    dates?: DailyActualsDateSummary[];
    styleNameBackupSheets?: string[];
    sheetsWithoutUsableItem?: string[];
    warnings?: number;
  };
  washPackSummary?: {
    dates?: WashPackDateSummary[];
    styleNameBackupSheets?: string[];
    sheetsWithoutUsableItem?: string[];
    warnings?: number;
  };
  unit1MatchingSummary?: {
    totalStylesFound: number;
    totalStylesMatched: number;
    totalStylesNotMatched: number;
    totalStylesWithoutDprRecord: number;
    totalItemRowsUpdated: number;
    washingCellsUpdated: number;
    packingCellsUpdated: number;
    washingQuantityTotal: number;
    packingQuantityTotal: number;
    dateWiseUpdateSummary: Array<{
      date: string;
      itemRowsUpdated: number;
      washingCellsUpdated: number;
      packingCellsUpdated: number;
      washingQuantityTotal: number;
      packingQuantityTotal: number;
    }>;
  } | null;
  unmatchedStyleDetails?: UnmatchedStyleDetail[];
  sewingFilesProcessed?: number;
  sewingCellsWritten?: number;
  washingFilesProcessed?: number;
  packingFilesProcessed?: number;
  washingCellsWritten?: number;
  packingCellsWritten?: number;
  styleSheetsUpdated?: number;
  summaryReportProcessed?: number;
  summaryRowsUpdated?: number;
  summaryCompletionCellsWritten?: number;
  summaryStyleSheetsUpdated?: string[];
  summaryUnmatchedGroups?: any[];
  summaryAmbiguousGroups?: any[];
  summaryUnresolvedMappings?: any[];
  summaryQuantityConflicts?: any[];
  summaryAmbiguousAllocations?: any[];
  unmatchedItems?: any[];
  ambiguousItems?: any[];
  missingDestinationDates?: any[];
  unwrittenRecords?: Unit23UnwrittenRecord[];
  replacedReports?: Unit23ReplacementNotice[];
  combinedSplitStyles?: string[];
  unmatchedStyles?: string[];
}

export interface Unit23UnwrittenRecord {
  reason: string;
  process?: 'sewing' | 'washing' | 'packing';
  item?: string;
  quantity?: number;
  date?: string;
  file?: string;
  row?: number;
  buyer?: string;
  sheets?: string[];
  detail?: string;
  itemColumnMissing?: boolean;
}

export interface Unit23ReplacementNotice {
  process: 'washing' | 'packing';
  date: string;
  replacedFile: string;
  replacementFile: string;
}

export interface DailyActualsDateSummary {
  date: string;
  captured?: Array<{
    item: string;
    items?: Array<{ item: string; quantity: number }>;
    sheet: string;
    quantity: number;
    matchedBy: string;
  }>;
  ignored?: Array<{
    item: string;
    style?: string;
    quantity: number;
    reason: string;
  }>;
  notInReport?: Array<{
    sheet: string;
    items: string[];
    quantity: number;
  }>;
  skippedRows?: number;
}

export interface WashPackDateSummary {
  date: string;
  captured?: Array<{
    item: string;
    items?: Array<{ item: string; washQty: number; packQty: number }>;
    sheet: string;
    washQty: number;
    packQty: number;
    matchedBy: string;
  }>;
  ignored?: Array<{
    item?: string;
    dprStyle: string;
    washQty?: number;
    packQty?: number;
    reason: string;
  }>;
  notInDpr?: Array<{ sheet: string; item: string | null; items?: string[] }>;
  skippedRows?: number;
  subtotalChecks?: Array<{
    item?: string;
    dprStyle: string;
    sheet?: string | null;
    wash: { ourSum: number; dprSubtotal: number; difference: number; passed: boolean };
    pack: { ourSum: number; dprSubtotal: number; difference: number; passed: boolean };
  }>;
}

export interface UnmatchedStyleDetail {
  style: string;
  date: string;
  process: 'Washing' | 'Packing';
  reason: string;
  instruction: string;
  itemNumbers: string[];
}

export interface FillActualsResponse {
  success: boolean;
  downloadUrl: string;
  summary: FillActualsSummary;
  requiresSummaryMapping?: boolean;
  reviewToken?: string;
  review?: {
    destinations: any[];
    candidateAllocations: any[];
    ambiguousAllocations: any[];
    unresolvedMappings: any[];
  };
}

export interface DprReportUpload {
  id: string;
  file: File;
  reportDate: string;
  process: 'washing' | 'packing';
}

export interface OrderSummarySummary {
  stylesMatched?: number;
  stylesNotFound?: number;
  matchedStyles?: string[];
  unmatchedStyles?: string[];
}

export interface OrderSummaryResponse {
  success: boolean;
  downloadUrl: string;
  summary: OrderSummarySummary;
}

export interface ApplyExclusionsResponse {
  success: boolean;
  downloadUrl: string;
  summary: {
    excludedDates?: string[];
    rowsRemoved?: number;
  };
}

export interface JobRecord {
  id: number;
  original_name: string;
  status: 'processing' | 'complete' | 'failed';
  styles_count: number | null;
  rows_count: number | null;
  dates_count: number | null;
  created_at: string;
  completed_at: string | null;
}

export interface HealthResponse {
  ok: boolean;
  database: boolean;
}

@Injectable({ providedIn: 'root' })
export class LinePlanService {
  private readonly baseUrl = environment.apiUrl.replace(/\/+$/, '');

  constructor(private http: HttpClient) {}

  processFile(file: File): Observable<ProcessResponse> {
    const formData = new FormData();
    formData.append('file', file);
    return this.http.post<ProcessResponse>(`${this.baseUrl}/process`, formData);
  }

  fillOrderSummary(planId: string, file: File): Observable<OrderSummaryResponse> {
    const formData = new FormData();
    formData.append('file', file);
    return this.http.post<OrderSummaryResponse>(`${this.baseUrl}/fill-order-summary/${planId}`, formData);
  }

  fillActuals(planId: string, file: File): Observable<FillActualsResponse> {
    const formData = new FormData();
    formData.append('file', file);
    return this.http.post<FillActualsResponse>(`${this.baseUrl}/fill-actuals/${planId}`, formData);
  }

  fillActualsDirect(
    workbook: File,
    sewingReport?: File | null,
    washPackReport?: File | null
  ): Observable<FillActualsResponse> {
    const formData = new FormData();
    formData.append('workbook', workbook);
    if (sewingReport) {
      formData.append('sewingReport', sewingReport);
    }
    if (washPackReport) {
      formData.append('washPackReport', washPackReport);
    }
    return this.http.post<FillActualsResponse>(`${this.baseUrl}/fill-actuals-direct`, formData);
  }

  fillWashPack(planId: string, file: File): Observable<FillActualsResponse> {
    const formData = new FormData();
    formData.append('file', file);
    return this.http.post<FillActualsResponse>(`${this.baseUrl}/fill-wash-pack/${planId}`, formData);
  }

  fillWashPackDirect(workbook: File, report?: File | null): Observable<FillActualsResponse> {
    const formData = new FormData();
    formData.append('workbook', workbook);
    if (report) {
      formData.append('report', report);
    }
    return this.http.post<FillActualsResponse>(`${this.baseUrl}/fill-wash-pack-direct`, formData);
  }

  applyExclusions(planId: string, excludedDates: string[]): Observable<ApplyExclusionsResponse> {
    return this.http.post<ApplyExclusionsResponse>(`${this.baseUrl}/apply-exclusions/${planId}`, {
      excludedDates,
    });
  }

  processFileUnit23(file: File): Observable<ProcessResponse> {
    const formData = new FormData();
    formData.append('file', file);
    return this.http.post<ProcessResponse>(`${this.baseUrl}/unit23/process`, formData);
  }

  fillActualsDirectUnit23(
    workbook: File,
    sewingReport?: File | null,
    washingReports: DprReportUpload[] = [],
    packingReports: DprReportUpload[] = [],
    summaryReport?: File | null,
    summaryMapping?: any | null,
    summaryReviewToken?: string
  ): Observable<FillActualsResponse> {
    const formData = new FormData();
    formData.append('workbook', workbook);
    if (sewingReport) {
      formData.append('sewingReport', sewingReport);
    }
    if (summaryReport) {
      formData.append('summaryReport', summaryReport);
    }
    if (summaryMapping) {
      formData.append('summaryMapping', JSON.stringify(summaryMapping));
    }
    if (summaryReviewToken) {
      formData.append('summaryReviewToken', summaryReviewToken);
    }
    [...washingReports, ...packingReports].forEach((report, index) => {
      formData.append(`report_${index}`, report.file);
      formData.append(`reportId_${index}`, report.id);
      formData.append(`reportProcess_${index}`, report.process);
      formData.append(`reportDate_${index}`, report.reportDate);
    });
    console.log('[Unit23] submitting DPR reports:', {
      washing: washingReports.length,
      packing: packingReports.length,
      metadata: washingReports.length + packingReports.length
    });
    return this.http.post<FillActualsResponse>(`${this.baseUrl}/unit23/fill-actuals-direct`, formData);
  }

  getDownloadUrl(relativeUrl: string): string {
    if (!relativeUrl) return '';
    if (relativeUrl.startsWith('http://') || relativeUrl.startsWith('https://')) {
      return relativeUrl;
    }
    const cleanRelative = relativeUrl.startsWith('/api/')
      ? relativeUrl.substring(4)
      : relativeUrl.startsWith('/')
      ? relativeUrl
      : `/${relativeUrl}`;
    return `${this.baseUrl}${cleanRelative}`;
  }

  listJobs(): Observable<{ jobs: JobRecord[] }> {
    return this.http.get<{ jobs: JobRecord[] }>(`${this.baseUrl}/jobs`);
  }

  health(): Observable<HealthResponse> {
    return this.http.get<HealthResponse>(`${this.baseUrl}/health`);
  }
}
