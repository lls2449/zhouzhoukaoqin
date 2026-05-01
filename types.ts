export interface AttendanceRecord {
  name: string;      // 姓名
  unit: string;      // 工作单位
  timestamp: Date;   // 打卡时间
}

export interface RuleConfig {
  morningStart: string; // 默认 07:00
  morningEnd: string;   // 默认 08:30
  afternoonStart: string; // 默认 13:30
  afternoonEnd: string;   // 默认 14:30
  whitelist: string[];    // 免打卡白名单
}

export interface MissedPunch {
  name: string;
  unit: string;
  date: string;
  session: '上午' | '下午';
  startTime: string;
  deadline: string;
  status: '未打卡' | '迟到';
  actualTime: string | null;
}

export interface AnalysisResult {
  missedPunches: MissedPunch[];
  summary: {
    totalEmployees: number;
    totalAbsences: number;
    totalLates: number;
    processedMonth: string;
    unitRanking: { unit: string; count: number }[];
    whitelistCount: number;
  };
}