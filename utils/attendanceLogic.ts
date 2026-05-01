import { format, isWeekend, eachDayOfInterval, isValid, getHours, getMinutes } from 'date-fns';
import { AttendanceRecord, MissedPunch, AnalysisResult, RuleConfig } from '../types';

export const analyzeAttendance = (
  records: AttendanceRecord[], 
  rules: RuleConfig,
  customRange?: { start: Date; end: Date }
): AnalysisResult => {
  if (records.length === 0) {
    return {
      missedPunches: [],
      summary: { totalEmployees: 0, totalAbsences: 0, totalLates: 0, processedMonth: '', unitRanking: [], whitelistCount: 0 }
    };
  }

  let rangeStart: Date;
  let rangeEnd: Date;
  let displayRange: string;

  if (customRange && isValid(customRange.start) && isValid(customRange.end)) {
    rangeStart = customRange.start;
    rangeEnd = customRange.end;
    displayRange = `${format(rangeStart, 'yyyy年MM月dd日')}至${format(rangeEnd, 'yyyy年MM月dd日')}`;
  } else {
    const months = records.map(r => format(r.timestamp, 'yyyy-MM'));
    const counts: Record<string, number> = {};
    months.forEach(m => counts[m] = (counts[m] || 0) + 1);
    const targetMonthStr = Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0];
    const [year, month] = targetMonthStr.split('-').map(Number);
    rangeStart = new Date(year, month - 1, 1);
    rangeEnd = new Date(year, month, 0, 23, 59, 59);
    displayRange = `${year}年${month}月`;
  }

  const workdays = eachDayOfInterval({ start: rangeStart, end: rangeEnd }).filter(date => !isWeekend(date));
  const employeesMap = new Map<string, { name: string; unit: string }>();
  records.forEach(r => {
    const key = `${r.name}-${r.unit}`;
    if (!employeesMap.has(key)) employeesMap.set(key, { name: r.name, unit: r.unit });
  });

  const results: MissedPunch[] = [];
  const unitStats: Record<string, number> = {};
  let whitelistMatchedCount = 0;

  const parseTimeStr = (str: string) => {
    const [h, m] = str.split(':').map(Number);
    return { h, m };
  };

  const morningLimit = parseTimeStr(rules.morningEnd);
  const afternoonLimit = parseTimeStr(rules.afternoonEnd);

  employeesMap.forEach((info, key) => {
    // 白名单逻辑：如果是白名单内的人员，直接视为全勤，不参与异常判定
    if (rules.whitelist.includes(info.name)) {
      whitelistMatchedCount++;
      return;
    }

    const employeeRecords = records.filter(r => `${r.name}-${r.unit}` === key);
    if (!unitStats[info.unit]) unitStats[info.unit] = 0;

    workdays.forEach(day => {
      const dateStr = format(day, 'yyyy-MM-dd');
      const dayRecords = employeeRecords.filter(r => format(r.timestamp, 'yyyy-MM-dd') === dateStr);

      // 上午判定
      const morningPunches = dayRecords.filter(r => getHours(r.timestamp) < 12);
      const earliestM = morningPunches.sort((a, b) => a.timestamp.getTime() - b.timestamp.getTime())[0];
      if (!earliestM) {
        results.push({ ...info, date: dateStr, session: '上午', startTime: rules.morningStart, deadline: rules.morningEnd, status: '未打卡', actualTime: null });
        unitStats[info.unit]++;
      } else if (getHours(earliestM.timestamp) > morningLimit.h || (getHours(earliestM.timestamp) === morningLimit.h && getMinutes(earliestM.timestamp) > morningLimit.m)) {
        results.push({ ...info, date: dateStr, session: '上午', startTime: rules.morningStart, deadline: rules.morningEnd, status: '迟到', actualTime: format(earliestM.timestamp, 'HH:mm:ss') });
        unitStats[info.unit]++;
      }

      // 下午判定
      const afternoonPunches = dayRecords.filter(r => getHours(r.timestamp) >= 12);
      const earliestA = afternoonPunches.sort((a, b) => a.timestamp.getTime() - b.timestamp.getTime())[0];
      if (!earliestA) {
        results.push({ ...info, date: dateStr, session: '下午', startTime: rules.afternoonStart, deadline: rules.afternoonEnd, status: '未打卡', actualTime: null });
        unitStats[info.unit]++;
      } else if (getHours(earliestA.timestamp) > afternoonLimit.h || (getHours(earliestA.timestamp) === afternoonLimit.h && getMinutes(earliestA.timestamp) > afternoonLimit.m)) {
        results.push({ ...info, date: dateStr, session: '下午', startTime: rules.afternoonStart, deadline: rules.afternoonEnd, status: '迟到', actualTime: format(earliestA.timestamp, 'HH:mm:ss') });
        unitStats[info.unit]++;
      }
    });
  });

  const unitRanking = Object.entries(unitStats)
    .map(([unit, count]) => ({ unit, count }))
    .sort((a, b) => b.count - a.count);

  return {
    missedPunches: results.sort((a, b) => a.date.localeCompare(b.date) || a.name.localeCompare(b.name)),
    summary: {
      totalEmployees: employeesMap.size,
      totalAbsences: results.filter(r => r.status === '未打卡').length,
      totalLates: results.filter(r => r.status === '迟到').length,
      processedMonth: displayRange,
      unitRanking,
      whitelistCount: whitelistMatchedCount
    }
  };
};