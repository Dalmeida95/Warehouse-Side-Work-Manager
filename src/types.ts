
export interface Employee {
  id: string;
  name: string;
  pickingPerformance: number; // e.g. 105
  attendedFullShift: boolean;
  lastSideWorkDate: Date | null;
}

export interface PerformanceRecord {
  id: string;
  performance: number;
}

export interface AttendanceRecord {
  id: string;
  fullShift: boolean;
}

export interface HistoryRecord {
  id: string;
  lastDate: Date;
}
