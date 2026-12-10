import React from 'react';
import { addDaysToYmd, getJstTodayYmd } from '../utils/resignationHelpers';

export function toDatetimeLocalValue(raw?: string): string {
  const s = String(raw || '').trim();
  if (!s) return '';

  // Already YYYY-MM-DDTHH:mm
  const isoLocalM = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})[T\s](\d{1,2}):(\d{1,2})/);
  if (isoLocalM) {
    const [, y, m, d, hh, mm] = isoLocalM;
    return `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}T${String(
      Math.min(23, Math.max(0, Number(hh)))
    ).padStart(2, '0')}:${String(Math.min(59, Math.max(0, Number(mm)))).padStart(2, '0')}`;
  }

  // YYYY/MM/DD HH:mm or YYYY年MM月DD日 HH:mm
  const slashM = s.match(
    /(\d{4})\s*[年\/\-]\s*(\d{1,2})\s*[月\/\-]\s*(\d{1,2})(?:\s*日)?(?:[T\s]+(\d{1,2})\s*[:時]\s*(\d{1,2})?)?/
  );
  if (slashM) {
    const [, y, m, d, hh, mm] = slashM;
    const hVal = hh ? String(Math.min(23, Math.max(0, Number(hh)))).padStart(2, '0') : '14';
    const mVal = mm ? String(Math.min(59, Math.max(0, Number(mm)))).padStart(2, '0') : '00';
    return `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}T${hVal}:${mVal}`;
  }

  return '';
}

export function fromDatetimeLocalValue(localVal?: string): string {
  const s = String(localVal || '').trim();
  if (!s) return '';
  const m = s.match(/^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2})/);
  if (m) return `${m[1]} ${m[2]}`;
  return s.replace('T', ' ');
}

interface DateTimeQuickPickerProps {
  label: string;
  value: string;
  onChange: (nextFormatted: string) => void;
  uiLang?: 'vi' | 'jp';
  className?: string;
}

const TIME_PRESETS = ['10:00', '14:00', '15:00', '18:00', '19:00'] as const;

export const DateTimeQuickPicker: React.FC<DateTimeQuickPickerProps> = ({
  label,
  value,
  onChange,
  uiLang = 'jp',
  className = '',
}) => {
  const localVal = toDatetimeLocalValue(value);
  const todayYmd = getJstTodayYmd();

  const currentYmd = localVal ? localVal.slice(0, 10) : todayYmd;
  const currentTime = localVal && localVal.length >= 16 ? localVal.slice(11, 16) : '14:00';

  const handleSetDayOffset = (offsetDays: number) => {
    const nextYmd = addDaysToYmd(todayYmd, offsetDays);
    onChange(`${nextYmd} ${currentTime}`);
  };

  const handleSetTime = (hhmm: string) => {
    onChange(`${currentYmd} ${hhmm}`);
  };

  return (
    <div className={className}>
      <label className="mb-1 block font-semibold text-[#0F172A]">{label}</label>
      <input
        type="datetime-local"
        value={localVal}
        onChange={(e) => onChange(fromDatetimeLocalValue(e.target.value))}
        className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-xs text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
      />
      <div className="mt-1.5 flex flex-wrap items-center gap-1">
        <button
          type="button"
          onClick={() => handleSetDayOffset(0)}
          className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer"
        >
          今日
        </button>
        <button
          type="button"
          onClick={() => handleSetDayOffset(1)}
          className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer"
        >
          明日
        </button>
        <button
          type="button"
          onClick={() => handleSetDayOffset(2)}
          className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer"
        >
          明後日
        </button>
        <span className="mx-0.5 text-[#CBD5E1]">|</span>
        {TIME_PRESETS.map((tp) => {
          const active = Boolean(localVal) && currentTime === tp;
          return (
            <button
              key={tp}
              type="button"
              onClick={() => handleSetTime(tp)}
              className={`rounded border px-1.5 py-0.5 font-mono text-[10px] font-semibold cursor-pointer ${
                active
                  ? 'border-emerald-500 bg-emerald-600 text-white'
                  : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#334155] hover:border-emerald-300 hover:bg-emerald-50'
              }`}
            >
              {tp}
            </button>
          );
        })}
        {value && (
          <button
            type="button"
            onClick={() => onChange('')}
            title={uiLang === 'jp' ? '日時をクリア' : 'Xóa ngày giờ'}
            className="ml-auto rounded border border-rose-200 bg-rose-50 px-1.5 py-0.5 text-[10px] font-semibold text-rose-700 hover:bg-rose-100 cursor-pointer"
          >
            クリア
          </button>
        )}
      </div>
    </div>
  );
};
