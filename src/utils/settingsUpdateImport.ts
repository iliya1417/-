import type {
  AppState,
  Employee,
  MonthlyTimesheet,
  OvertimeBaseMode,
  PayrollSettings,
  SpecialContractAllowances,
  TaxBracket,
} from '../types/payroll';
import type { ParametricTableData } from './parametricReport';
import {
  OVERTIME_BASE_MODE_LABELS,
  createEmptyTimesheet,
  formatPeriodKey,
  getEffectiveOvertimeBaseMode,
  isEmployeeOvertimeEligible,
  normalizePayrollSettings,
  resolveEmployeeOvertimeBase,
  resolveSettingsForYear,
  toEnglishDigits,
  toPersianDigits,
} from './payroll';
import { parseAppStateFromJson } from './storage';
import { buildMultiSheetXlsx } from './xlsxExport';
import { parseAllXlsxSheets, parseCsvRows } from './xlsxImport';

export const SYSTEM_UPDATE_PACKAGE_TYPE = 'lak-payroll-update' as const;

export interface SystemUpdateEmployeeOvertimePatch {
  id?: string;
  personnelCode?: string;
  nationalId?: string;
  fullName?: string;
  overtimeEligible?: boolean;
  overtimeCalculationBase?: OvertimeBaseMode;
  customOvertimeBase?: number;
  overtimeHours?: number;
}

export interface SystemUpdatePackageJson {
  packageType: typeof SYSTEM_UPDATE_PACKAGE_TYPE;
  version: string;
  exportedAt: string;
  targetYear: number;
  note?: string;
  settings?: Partial<PayrollSettings>;
  yearlySettings?: Record<number, Partial<PayrollSettings>>;
  taxBrackets?: TaxBracket[];
  overtimeUpdates?: SystemUpdateEmployeeOvertimePatch[];
}

export interface SystemUpdateApplyResult {
  ok: boolean;
  error?: string;
  nextState?: AppState;
  mode?: 'full-backup' | 'update-package' | 'xlsx-update';
  targetYear?: number;
  versionLabel?: string;
  summaryItems: string[];
}

function normalizeHeaderToken(raw: string): string {
  return toEnglishDigits(raw)
    .replace(/ي/g, 'ی')
    .replace(/ك/g, 'ک')
    .replace(/[\u200c\u200f\s_\-()/:.%،]+/g, '')
    .toLowerCase();
}

function parseFlexibleNumber(raw: string | number | undefined): number | null {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }
  if (raw === undefined || raw === null) return null;
  const normalized = toEnglishDigits(String(raw))
    .replace(/[,٬\s]/g, '')
    .replace(/٪|%/g, '')
    .trim();
  if (!normalized || normalized === '-' || normalized === '—') return null;
  const num = Number(normalized);
  return Number.isFinite(num) ? num : null;
}

function parseBooleanCell(raw: string | undefined): boolean | null {
  if (!raw) return null;
  const token = normalizeHeaderToken(raw);
  if (
    token === 'بله' ||
    token === 'اره' ||
    token === 'آره' ||
    token === 'شامل' ||
    token === 'شاملاست' ||
    token === 'فعال' ||
    token === 'دارد' ||
    token === 'yes' ||
    token === 'true' ||
    token === '1'
  ) {
    return true;
  }
  if (
    token === 'خیر' ||
    token === 'نه' ||
    token === 'غیرمشمول' ||
    token === 'غیرفعال' ||
    token === 'ندارد' ||
    token === 'no' ||
    token === 'false' ||
    token === '0'
  ) {
    return false;
  }
  return null;
}

function parseOvertimeModeCell(raw: string | undefined): OvertimeBaseMode | null {
  if (!raw) return null;
  const token = normalizeHeaderToken(raw);
  if (!token) return null;
  if (
    token === 'baseonly' ||
    token.includes('فقطحقوقپایه') ||
    token.includes('بدونسنوات')
  ) {
    return 'base-only';
  }
  if (
    token === 'custom' ||
    token.includes('دستی') ||
    token.includes('جایگزین') ||
    token.includes('سفارشی')
  ) {
    return 'custom';
  }
  if (
    token === 'baseplusseniority' ||
    token.includes('سنوات')
  ) {
    return 'base-plus-seniority';
  }
  return null;
}

export function buildSystemUpdateJsonPackage(
  appState: AppState,
  targetYear = appState.selectedPeriod.year,
  versionLabel = '۱۴۰۵.۱'
): string {
  const effectiveSettings = resolveSettingsForYear(
    appState.settings,
    appState.yearlySettings,
    targetYear
  );
  const periodKey = formatPeriodKey(appState.selectedPeriod);
  const timesheetMap = new Map<string, MonthlyTimesheet>();
  for (const ts of appState.timesheets) {
    if (ts.periodKey === periodKey) {
      timesheetMap.set(ts.employeeId, ts);
    }
  }

  const pkg: SystemUpdatePackageJson = {
    packageType: SYSTEM_UPDATE_PACKAGE_TYPE,
    version: versionLabel,
    exportedAt: new Date().toISOString(),
    targetYear,
    note: 'بسته به‌روزرسانی تنظیمات حقوق، جدول مالیات و اضافه‌کار',
    settings: effectiveSettings,
    yearlySettings: appState.yearlySettings ?? { [targetYear]: effectiveSettings },
    taxBrackets: effectiveSettings.taxBrackets,
    overtimeUpdates: appState.employees.map((emp) => ({
      id: emp.id,
      personnelCode: emp.personnelCode,
      nationalId: emp.nationalId,
      fullName: emp.fullName,
      overtimeEligible: isEmployeeOvertimeEligible(emp),
      overtimeCalculationBase: getEffectiveOvertimeBaseMode(emp),
      customOvertimeBase: emp.customOvertimeBase ?? 0,
      overtimeHours: timesheetMap.get(emp.id)?.overtimeHours ?? 0,
    })),
  };

  return JSON.stringify(pkg, null, 2);
}

export function buildSystemUpdateWorkbookXlsx(
  appState: AppState,
  targetYear = appState.selectedPeriod.year
): Uint8Array {
  const settings = resolveSettingsForYear(
    appState.settings,
    appState.yearlySettings,
    targetYear
  );
  const special = settings.specialContractAllowances;
  const periodKey = formatPeriodKey(appState.selectedPeriod);
  const timesheetByEmp = new Map<string, MonthlyTimesheet>();
  for (const ts of appState.timesheets) {
    if (ts.periodKey === periodKey) {
      timesheetByEmp.set(ts.employeeId, ts);
    }
  }

  const settingsTable: ParametricTableData = {
    columns: [
      { key: 'field', header: 'عنوان تنظیم', format: 'text', summable: false },
      { key: 'value', header: 'مقدار', format: 'text', summable: false },
      { key: 'hint', header: 'توضیحات', format: 'text', summable: false },
    ],
    rows: [
      { employeeId: 'set-year', cells: ['سال بخشنامه', targetYear, 'سال شمسی مورد نظر (مثال: 1405)'] },
      { employeeId: 'set-company', cells: ['نام شرکت', settings.companyName, 'نام نمایشی مجموعه در فیش و گزارش'] },
      { employeeId: 'set-currency', cells: ['واحد پول', settings.currency, 'تومان یا ریال'] },
      { employeeId: 'set-hours', cells: ['ساعت موظف ماهانه', settings.standardMonthlyHours, 'معمولاً 220 ساعت'] },
      { employeeId: 'set-housing', cells: ['حق مسکن', settings.housingAllowance, `مبلغ ماهانه به ${settings.currency}`] },
      { employeeId: 'set-food', cells: ['بن خواربار', settings.foodAllowance, `مبلغ ماهانه به ${settings.currency}`] },
      { employeeId: 'set-marital', cells: ['حق تاهل', settings.maritalAllowance, `مبلغ ماهانه به ${settings.currency}`] },
      { employeeId: 'set-child', cells: ['حق اولاد هر فرزند', settings.childAllowancePerChild, `مبلغ ماهانه به ${settings.currency}`] },
      { employeeId: 'set-ot-mult', cells: ['ضریب اضافه‌کار', settings.overtimeMultiplier, 'مثال: 1.4'] },
      { employeeId: 'set-hol-mult', cells: ['ضریب تعطیل‌کاری', settings.holidayMultiplier, 'مثال: 1.4'] },
      { employeeId: 'set-day-mult', cells: ['ضریب نوبت‌کاری روز', settings.dayShiftMultiplier ?? 0.15, 'مثال: 0.15'] },
      { employeeId: 'set-night-mult', cells: ['ضریب شب‌کاری', settings.nightShiftMultiplier, 'مثال: 0.35'] },
      { employeeId: 'set-emp-ins', cells: ['نرخ بیمه کارگر (٪)', settings.employeeInsuranceRate, 'درصد (مثال: 7)'] },
      { employeeId: 'set-er-ins', cells: ['نرخ بیمه کارفرما (٪)', settings.employerInsuranceRate, 'درصد (مثال: 23)'] },
      { employeeId: 'set-ins-ceil', cells: ['سقف دستمزد بیمه', settings.insuranceSalaryCeiling, 'عدد 0 به معنی بدون سقف'] },
      {
        employeeId: 'set-sp-housing',
        cells: [
          'ماده ۲۸/سروش - حق مسکن',
          special?.housingAllowance ?? settings.housingAllowance,
          'مزایای ثابت قراردادهای ویژه',
        ],
      },
      {
        employeeId: 'set-sp-food',
        cells: [
          'ماده ۲۸/سروش - بن کارگری',
          special?.foodAllowance ?? settings.foodAllowance,
          'مزایای ثابت قراردادهای ویژه',
        ],
      },
      {
        employeeId: 'set-sp-marital',
        cells: [
          'ماده ۲۸/سروش - حق تاهل',
          special?.maritalAllowance ?? settings.maritalAllowance,
          'مزایای ثابت قراردادهای ویژه',
        ],
      },
      {
        employeeId: 'set-sp-child',
        cells: [
          'ماده ۲۸/سروش - حق اولاد',
          special?.childAllowance ?? settings.childAllowancePerChild,
          'مزایای ثابت قراردادهای ویژه',
        ],
      },
      {
        employeeId: 'set-sp-other',
        cells: [
          'ماده ۲۸/سروش - سایر مزایای ثابت',
          special?.otherFixedAllowance ?? 0,
          'سایر مزایای مستمر ماده ۲۸/سروش',
        ],
      },
    ],
    totalsRow: null,
  };

  const taxTable: ParametricTableData = {
    columns: [
      { key: 'rowIndex', header: 'ردیف پله', format: 'number', summable: false },
      { key: 'minMonthly', header: 'از مبلغ ماهانه', format: 'money', summable: false },
      {
        key: 'maxMonthly',
        header: 'تا مبلغ ماهانه (خالی = نامحدود)',
        format: 'text',
        summable: false,
      },
      { key: 'ratePercent', header: 'نرخ مالیات (٪)', format: 'number', summable: false },
    ],
    rows: settings.taxBrackets.map((b, idx) => ({
      employeeId: b.id,
      cells: [
        idx + 1,
        Math.round(b.minMonthly),
        b.maxMonthly === null ? '' : Math.round(b.maxMonthly),
        b.ratePercent,
      ],
    })),
    totalsRow: null,
  };

  const overtimeTable: ParametricTableData = {
    columns: [
      { key: 'personnelCode', header: 'کد پرسنلی', format: 'code', summable: false },
      { key: 'fullName', header: 'نام و نام خانوادگی', format: 'text', summable: false },
      { key: 'overtimeEligible', header: 'شامل اضافه‌کار (بله/خیر)', format: 'text', summable: false },
      { key: 'overtimeMode', header: 'نحوه محاسبه مبنا', format: 'text', summable: false },
      { key: 'customOvertimeBase', header: 'مبنای دستی اضافه‌کار', format: 'money', summable: false },
      { key: 'overtimeHours', header: 'ساعات اضافه‌کار دوره جاری', format: 'number', summable: false },
    ],
    rows: appState.employees.map((emp) => {
      const mode = getEffectiveOvertimeBaseMode(emp);
      const ts = timesheetByEmp.get(emp.id);
      const periodDays =
        appState.selectedPeriod.month <= 6
          ? 31
          : appState.selectedPeriod.month <= 11
            ? 30
            : 29;
      return {
        employeeId: emp.id,
        cells: [
          emp.personnelCode,
          emp.fullName,
          isEmployeeOvertimeEligible(emp) ? 'بله' : 'خیر',
          OVERTIME_BASE_MODE_LABELS[mode],
          mode === 'custom'
            ? emp.customOvertimeBase ?? 0
            : resolveEmployeeOvertimeBase(emp, periodDays),
          ts?.overtimeHours ?? 0,
        ],
      };
    }),
    totalsRow: null,
  };

  return buildMultiSheetXlsx([
    { sheetName: 'تنظیمات و مزایا', tableData: settingsTable },
    { sheetName: 'جدول مالیات', tableData: taxTable },
    { sheetName: 'اضافه‌کار کارمندان', tableData: overtimeTable },
  ]);
}

function applyEmployeeOvertimePatches(
  currentState: AppState,
  patches: ReadonlyArray<SystemUpdateEmployeeOvertimePatch>
): {
  employees: Employee[];
  timesheets: MonthlyTimesheet[];
  matchedEmployeesCount: number;
  updatedHoursCount: number;
} {
  if (patches.length === 0) {
    return {
      employees: currentState.employees,
      timesheets: currentState.timesheets,
      matchedEmployeesCount: 0,
      updatedHoursCount: 0,
    };
  }

  const patchById = new Map<string, SystemUpdateEmployeeOvertimePatch>();
  const patchByCode = new Map<string, SystemUpdateEmployeeOvertimePatch>();
  const patchByNationalId = new Map<string, SystemUpdateEmployeeOvertimePatch>();
  const patchByName = new Map<string, SystemUpdateEmployeeOvertimePatch>();

  for (const p of patches) {
    if (p.id?.trim()) patchById.set(p.id.trim(), p);
    if (p.personnelCode?.trim()) {
      patchByCode.set(toEnglishDigits(p.personnelCode.trim()), p);
    }
    if (p.nationalId?.trim()) {
      patchByNationalId.set(toEnglishDigits(p.nationalId.trim()), p);
    }
    if (p.fullName?.trim()) {
      patchByName.set(normalizeHeaderToken(p.fullName), p);
    }
  }

  const periodKey = formatPeriodKey(currentState.selectedPeriod);
  let matchedEmployeesCount = 0;
  let updatedHoursCount = 0;

  const hoursOverrides = new Map<string, number>();

  const nextEmployees = currentState.employees.map((emp) => {
    const patch =
      patchById.get(emp.id) ??
      patchByCode.get(toEnglishDigits(emp.personnelCode.trim())) ??
      (emp.nationalId.trim()
        ? patchByNationalId.get(toEnglishDigits(emp.nationalId.trim()))
        : undefined) ??
      patchByName.get(normalizeHeaderToken(emp.fullName));

    if (!patch) return emp;

    let empChanged = false;
    let nextEligible = emp.overtimeEligible;
    let nextMode = emp.overtimeCalculationBase;
    let nextCustomBase = emp.customOvertimeBase;

    if (typeof patch.overtimeEligible === 'boolean') {
      nextEligible = patch.overtimeEligible;
      empChanged = true;
    }
    if (patch.overtimeCalculationBase) {
      nextMode = patch.overtimeCalculationBase;
      empChanged = true;
    }
    if (
      typeof patch.customOvertimeBase === 'number' &&
      Number.isFinite(patch.customOvertimeBase) &&
      patch.customOvertimeBase >= 0 &&
      (nextMode === 'custom' || patch.overtimeCalculationBase === 'custom')
    ) {
      nextCustomBase = Math.round(patch.customOvertimeBase);
      empChanged = true;
    }

    if (
      typeof patch.overtimeHours === 'number' &&
      Number.isFinite(patch.overtimeHours) &&
      patch.overtimeHours >= 0
    ) {
      hoursOverrides.set(emp.id, patch.overtimeHours);
      empChanged = true;
    }

    if (empChanged) {
      matchedEmployeesCount += 1;
    }

    return {
      ...emp,
      overtimeEligible: nextEligible,
      overtimeCalculationBase: nextMode,
      customOvertimeBase: nextCustomBase,
    };
  });

  let nextTimesheets = [...currentState.timesheets];
  if (hoursOverrides.size > 0) {
    const existingIds = new Set<string>();
    nextTimesheets = nextTimesheets.map((ts) => {
      if (ts.periodKey !== periodKey) return ts;
      const newHours = hoursOverrides.get(ts.employeeId);
      if (newHours === undefined) return ts;
      existingIds.add(ts.employeeId);
      if (ts.overtimeHours !== newHours) {
        updatedHoursCount += 1;
      }
      return {
        ...ts,
        overtimeHours: newHours,
      };
    });

    for (const [empId, hours] of hoursOverrides.entries()) {
      if (!existingIds.has(empId)) {
        const empty = createEmptyTimesheet(empId, periodKey);
        nextTimesheets.push({
          ...empty,
          overtimeHours: hours,
        });
        updatedHoursCount += 1;
      }
    }
  }

  return {
    employees: nextEmployees,
    timesheets: nextTimesheets,
    matchedEmployeesCount,
    updatedHoursCount,
  };
}

function parseSettingsKeyValueRows(
  rows: string[][],
  baseSettings: PayrollSettings,
  defaultYear: number
): {
  parsedYear: number;
  settingsPatch: Partial<PayrollSettings>;
  specialPatch: Partial<SpecialContractAllowances>;
  matchedFieldCount: number;
} {
  let parsedYear = defaultYear;
  const settingsPatch: Partial<PayrollSettings> = {};
  const specialPatch: Partial<SpecialContractAllowances> = {};
  let matchedFieldCount = 0;

  for (const row of rows) {
    const keyRaw = (row[0] ?? '').trim();
    const valRaw = (row[1] ?? '').trim();
    if (!keyRaw || !valRaw) continue;
    const keyToken = normalizeHeaderToken(keyRaw);
    if (keyToken === 'عنوانتنظیم' || keyToken === 'فیلد' || keyToken === 'نامتنظیم') {
      continue;
    }

    const numVal = parseFlexibleNumber(valRaw);

    if (
      keyToken === 'سالبخشنامه' ||
      keyToken === 'بخشنامهسال' ||
      keyToken === 'سال' ||
      keyToken === 'سالمالی' ||
      keyToken === 'سالاجرا' ||
      keyToken === 'سالدوره' ||
      keyToken === 'سالعملکرد' ||
      keyToken === 'targetyear' ||
      keyToken === 'year'
    ) {
      if (numVal !== null && numVal >= 1350 && numVal <= 1500) {
        parsedYear = Math.round(numVal);
        matchedFieldCount += 1;
      }
    } else if (keyToken === 'نامشرکت' || keyToken === 'companyname') {
      settingsPatch.companyName = valRaw;
      matchedFieldCount += 1;
    } else if (keyToken === 'واحدپول' || keyToken === 'currency') {
      if (valRaw.includes('ریال')) settingsPatch.currency = 'ریال';
      else if (valRaw.includes('تومان')) settingsPatch.currency = 'تومان';
      matchedFieldCount += 1;
    } else if (
      keyToken.includes('ساعتموظف') ||
      keyToken === 'standardmonthlyhours'
    ) {
      if (numVal !== null && numVal > 0) {
        settingsPatch.standardMonthlyHours = numVal;
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('ماده28') ||
      keyToken.includes('سروش')
    ) {
      if (numVal !== null && numVal >= 0) {
        if (keyToken.includes('مسکن')) {
          specialPatch.housingAllowance = Math.round(numVal);
          matchedFieldCount += 1;
        } else if (keyToken.includes('بن') || keyToken.includes('خواربار')) {
          specialPatch.foodAllowance = Math.round(numVal);
          matchedFieldCount += 1;
        } else if (keyToken.includes('تاهل') || keyToken.includes('عائله')) {
          specialPatch.maritalAllowance = Math.round(numVal);
          matchedFieldCount += 1;
        } else if (keyToken.includes('اولاد') || keyToken.includes('فرزند')) {
          specialPatch.childAllowance = Math.round(numVal);
          matchedFieldCount += 1;
        } else if (keyToken.includes('سایر') || keyToken.includes('مزایایثابت')) {
          specialPatch.otherFixedAllowance = Math.round(numVal);
          matchedFieldCount += 1;
        }
      }
    } else if (keyToken.includes('مسکن') || keyToken === 'housingallowance') {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.housingAllowance = Math.round(numVal);
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('بنخواربار') ||
      keyToken.includes('بنکارگری') ||
      keyToken === 'foodallowance'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.foodAllowance = Math.round(numVal);
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('حقتاهل') ||
      keyToken.includes('تاهل') ||
      keyToken === 'maritalallowance'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.maritalAllowance = Math.round(numVal);
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('حقاولاد') ||
      keyToken.includes('اولاد') ||
      keyToken === 'childallowanceperchild'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.childAllowancePerChild = Math.round(numVal);
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('ضریباضافهکار') ||
      keyToken === 'overtimemultiplier'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.overtimeMultiplier = numVal;
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('ضریبتعطیلکاری') ||
      keyToken === 'holidaymultiplier'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.holidayMultiplier = numVal;
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('ضریبنوبتکاری') ||
      keyToken === 'dayshiftmultiplier'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.dayShiftMultiplier = numVal;
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('ضریبشبکاری') ||
      keyToken === 'nightshiftmultiplier'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.nightShiftMultiplier = numVal;
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('بیمهکارگر') ||
      keyToken === 'employeeinsurancerate'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.employeeInsuranceRate = numVal;
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('بیمهکارفرما') ||
      keyToken === 'employerinsurancerate'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.employerInsuranceRate = numVal;
        matchedFieldCount += 1;
      }
    } else if (
      keyToken.includes('سقفبیمه') ||
      keyToken.includes('سقفدستمزدبیمه') ||
      keyToken === 'insurancesalaryceiling'
    ) {
      if (numVal !== null && numVal >= 0) {
        settingsPatch.insuranceSalaryCeiling = Math.round(numVal);
        matchedFieldCount += 1;
      }
    }
  }

  if (Object.keys(specialPatch).length > 0) {
    settingsPatch.specialContractAllowances = {
      housingAllowance:
        specialPatch.housingAllowance ??
        baseSettings.specialContractAllowances?.housingAllowance ??
        baseSettings.housingAllowance,
      foodAllowance:
        specialPatch.foodAllowance ??
        baseSettings.specialContractAllowances?.foodAllowance ??
        baseSettings.foodAllowance,
      maritalAllowance:
        specialPatch.maritalAllowance ??
        baseSettings.specialContractAllowances?.maritalAllowance ??
        baseSettings.maritalAllowance,
      childAllowance:
        specialPatch.childAllowance ??
        baseSettings.specialContractAllowances?.childAllowance ??
        baseSettings.childAllowancePerChild,
      otherFixedAllowance:
        specialPatch.otherFixedAllowance ??
        baseSettings.specialContractAllowances?.otherFixedAllowance ??
        0,
      alwaysIncludeMaritalAndChild:
        baseSettings.specialContractAllowances?.alwaysIncludeMaritalAndChild ??
        false,
    };
  }

  return { parsedYear, settingsPatch, specialPatch, matchedFieldCount };
}

function parseTaxBracketsRows(rows: string[][]): TaxBracket[] {
  if (rows.length === 0) return [];
  const header = rows[0].map((c) => normalizeHeaderToken(c));
  const minIdx = header.findIndex(
    (h) => h.includes('ازمبلغ') || h === 'min' || h === 'minmonthly'
  );
  const maxIdx = header.findIndex(
    (h) => h.includes('تامبلغ') || h === 'max' || h === 'maxmonthly'
  );
  const rateIdx = header.findIndex(
    (h) => h.includes('نرخ') || h.includes('مالیات') || h === 'rate' || h === 'ratepercent'
  );

  const hasHeader = minIdx >= 0 && rateIdx >= 0;
  const resolvedMinIdx = hasHeader ? minIdx : rows[0].length >= 4 ? 1 : 0;
  const resolvedMaxIdx = hasHeader
    ? maxIdx >= 0
      ? maxIdx
      : resolvedMinIdx + 1
    : rows[0].length >= 4
      ? 2
      : 1;
  const resolvedRateIdx = hasHeader ? rateIdx : rows[0].length >= 4 ? 3 : 2;
  const startRow = hasHeader ? 1 : 0;

  const brackets: TaxBracket[] = [];
  for (let i = startRow; i < rows.length; i += 1) {
    const r = rows[i];
    const minVal = parseFlexibleNumber(r[resolvedMinIdx]);
    const rateVal = parseFlexibleNumber(r[resolvedRateIdx]);
    if (minVal === null || rateVal === null) continue;
    const rawMaxCell = (r[resolvedMaxIdx] ?? '').trim();
    const maxVal =
      !rawMaxCell ||
      normalizeHeaderToken(rawMaxCell).includes('نامحدود') ||
      normalizeHeaderToken(rawMaxCell).includes('بی‌نهایت') ||
      normalizeHeaderToken(rawMaxCell).includes('بینهایت')
        ? null
        : parseFlexibleNumber(rawMaxCell);

    brackets.push({
      id: `tb-${brackets.length + 1}`,
      minMonthly: Math.max(0, Math.round(minVal)),
      maxMonthly: maxVal === null ? null : Math.max(0, Math.round(maxVal)),
      ratePercent: Math.max(0, Math.min(100, rateVal)),
    });
  }

  return brackets;
}

function parseEmployeeOvertimeRows(
  rows: string[][]
): SystemUpdateEmployeeOvertimePatch[] {
  if (rows.length < 2) return [];
  const headers = rows[0].map((c) => normalizeHeaderToken(c));

  const codeIdx = headers.findIndex(
    (h) => h.includes('کدپرسنلی') || h === 'code' || h === 'personnelcode'
  );
  const nidIdx = headers.findIndex(
    (h) => h.includes('کدملی') || h === 'nationalid'
  );
  const nameIdx = headers.findIndex(
    (h) => h.includes('نامونامخانوادگی') || h === 'fullname' || h === 'نام'
  );
  const eligibleIdx = headers.findIndex(
    (h) => h.includes('شاملاضافهکار') || h.includes('مشمولاضافهکار') || h === 'overtimeeligible'
  );
  const modeIdx = headers.findIndex(
    (h) => h.includes('نحوهمحاسبهمبنا') || h.includes('مبنایحقوقاضافهکار') || h === 'overtimecalculationbase'
  );
  const customIdx = headers.findIndex(
    (h) => h.includes('مبنایدستی') || h === 'customovertimebase'
  );
  const hoursIdx = headers.findIndex(
    (h) => h.includes('ساعاتاضافهکار') || h.includes('ساعتاضافهکار') || h === 'overtimehours'
  );

  if (codeIdx < 0 && nidIdx < 0 && nameIdx < 0) return [];
  if (eligibleIdx < 0 && modeIdx < 0 && customIdx < 0 && hoursIdx < 0) return [];

  const patches: SystemUpdateEmployeeOvertimePatch[] = [];
  for (let i = 1; i < rows.length; i += 1) {
    const row = rows[i];
    const personnelCode = codeIdx >= 0 ? (row[codeIdx] ?? '').trim() : '';
    const nationalId = nidIdx >= 0 ? (row[nidIdx] ?? '').trim() : '';
    const fullName = nameIdx >= 0 ? (row[nameIdx] ?? '').trim() : '';
    if (!personnelCode && !nationalId && !fullName) continue;

    const patch: SystemUpdateEmployeeOvertimePatch = {
      personnelCode: personnelCode || undefined,
      nationalId: nationalId || undefined,
      fullName: fullName || undefined,
    };

    if (eligibleIdx >= 0) {
      const boolVal = parseBooleanCell(row[eligibleIdx]);
      if (boolVal !== null) patch.overtimeEligible = boolVal;
    }
    if (modeIdx >= 0) {
      const modeVal = parseOvertimeModeCell(row[modeIdx]);
      if (modeVal) patch.overtimeCalculationBase = modeVal;
    }
    if (customIdx >= 0) {
      const customVal = parseFlexibleNumber(row[customIdx]);
      if (customVal !== null && customVal >= 0) {
        patch.customOvertimeBase = Math.round(customVal);
      }
    }
    if (hoursIdx >= 0) {
      const hoursVal = parseFlexibleNumber(row[hoursIdx]);
      if (hoursVal !== null && hoursVal >= 0) {
        patch.overtimeHours = hoursVal;
      }
    }

    patches.push(patch);
  }

  return patches;
}

function classifySheetKind(
  sheetName: string,
  rows: string[][]
): 'settings' | 'tax' | 'overtime' | 'unknown' {
  const sName = normalizeHeaderToken(sheetName);
  const firstRow = (rows[0] ?? []).map((c) => normalizeHeaderToken(c));

  if (
    firstRow.some((h) => h.includes('ازمبلغ') || h === 'minmonthly') &&
    firstRow.some((h) => h.includes('نرخ') || h === 'ratepercent')
  ) {
    return 'tax';
  }
  if (
    firstRow.some((h) => h.includes('کدپرسنلی') || h.includes('نامونامخانوادگی')) &&
    firstRow.some(
      (h) =>
        h.includes('شاملاضافهکار') ||
        h.includes('نحوهمحاسبهمبنا') ||
        h.includes('ساعاتاضافهکار') ||
        h.includes('مبنایدستی')
    )
  ) {
    return 'overtime';
  }
  if (
    firstRow.some((h) => h === 'عنوانتنظیم' || h === 'فیلد' || h === 'نامتنظیم') ||
    sName.includes('تنظیمات') ||
    sName.includes('مزایا')
  ) {
    return 'settings';
  }
  if (sName.includes('مالیات') || sName.includes('tax')) return 'tax';
  if (sName.includes('اضافهکار') || sName.includes('overtime')) return 'overtime';

  return 'unknown';
}

export async function applySystemUpdateFromData(params: {
  fileName: string;
  bytes?: Uint8Array;
  text?: string;
  currentState: AppState;
  preferredYear?: number;
}): Promise<SystemUpdateApplyResult> {
  const { fileName, bytes, text, currentState, preferredYear } = params;
  const lower = fileName.trim().toLowerCase();
  const fallbackYear = preferredYear ?? currentState.selectedPeriod.year;

  // 1. Handle JSON update packages and full app backup/version JSON files
  if (lower.endsWith('.json') || (text && !bytes)) {
    const rawText =
      text ??
      (bytes ? new TextDecoder('utf-8').decode(bytes) : '');
    if (!rawText.trim()) {
      return {
        ok: false,
        error: 'فایل JSON انتخاب‌شده خالی است.',
        summaryItems: [],
      };
    }

    let parsedObj: Record<string, unknown>;
    try {
      parsedObj = JSON.parse(rawText) as Record<string, unknown>;
    } catch {
      return {
        ok: false,
        error: 'فرمت فایل JSON معتبر نیست.',
        summaryItems: [],
      };
    }

    if (!parsedObj || typeof parsedObj !== 'object' || Array.isArray(parsedObj)) {
      return {
        ok: false,
        error: 'ساختار فایل JSON پشتیبانی نمی‌شود.',
        summaryItems: [],
      };
    }

    const isExplicitUpdatePackage =
      parsedObj.packageType === SYSTEM_UPDATE_PACKAGE_TYPE ||
      (!Array.isArray(parsedObj.employees) &&
        !Array.isArray(parsedObj.loans) &&
        (Boolean(parsedObj.settings) ||
          Boolean(parsedObj.yearlySettings) ||
          Array.isArray(parsedObj.taxBrackets) ||
          Array.isArray(parsedObj.overtimeUpdates)));

    if (!isExplicitUpdatePackage) {
      const fullBackup = parseAppStateFromJson(rawText);
      if (fullBackup.state) {
        const versionStr =
          typeof parsedObj.version === 'string' && parsedObj.version.trim()
            ? parsedObj.version.trim()
            : undefined;
        return {
          ok: true,
          nextState: fullBackup.state,
          mode: 'full-backup',
          targetYear: fullBackup.state.selectedPeriod.year,
          versionLabel: versionStr,
          summaryItems: [
            versionStr
              ? `نسخه جدید برنامه (${toPersianDigits(versionStr)}) با موفقیت بارگذاری شد.`
              : 'نسخه کامل اطلاعات سامانه با موفقیت به‌روزرسانی شد.',
            `${toPersianDigits(fullBackup.state.employees.length)} کارمند، تنظیمات حقوق و دستمزد، جدول مالیات و سوابق دوره اعمال شدند.`,
          ],
        };
      }
      return {
        ok: false,
        error: fullBackup.error ?? 'ساختار فایل نسخه جدید یا بکاپ معتبر نیست.',
        summaryItems: [],
      };
    }

    const pkg = parsedObj as Partial<SystemUpdatePackageJson>;
    const yearlyKeys =
      pkg.yearlySettings && typeof pkg.yearlySettings === 'object'
        ? Object.keys(pkg.yearlySettings)
            .map((k) => Number(k))
            .filter((y) => Number.isInteger(y) && y >= 1350 && y <= 1500)
            .sort((a, b) => a - b)
        : [];
    const targetYear =
      typeof pkg.targetYear === 'number' &&
      Number.isInteger(pkg.targetYear) &&
      pkg.targetYear >= 1350 &&
      pkg.targetYear <= 1500
        ? pkg.targetYear
        : yearlyKeys.length > 0
          ? yearlyKeys[yearlyKeys.length - 1]
          : fallbackYear;

    const currentYearSettings = resolveSettingsForYear(
      currentState.settings,
      currentState.yearlySettings,
      targetYear
    );

    const nextYearly = { ...(currentState.yearlySettings ?? {}) };
    const summaryItems: string[] = [];

    if (pkg.yearlySettings && typeof pkg.yearlySettings === 'object') {
      let yearsCount = 0;
      for (const [rawY, rawS] of Object.entries(pkg.yearlySettings)) {
        const yNum = Number(rawY);
        if (
          Number.isInteger(yNum) &&
          yNum >= 1350 &&
          yNum <= 1500 &&
          rawS &&
          typeof rawS === 'object'
        ) {
          const baseForYear = resolveSettingsForYear(
            currentState.settings,
            nextYearly,
            yNum
          );
          nextYearly[yNum] = normalizePayrollSettings(rawS, baseForYear);
          yearsCount += 1;
        }
      }
      if (yearsCount > 0) {
        summaryItems.push(
          `تنظیمات سالانه برای ${toPersianDigits(yearsCount)} سال به‌روزرسانی شد.`
        );
      }
    }

    if (pkg.settings || (Array.isArray(pkg.taxBrackets) && pkg.taxBrackets.length > 0)) {
      const mergedPatch: Partial<PayrollSettings> = {
        ...(pkg.settings ?? {}),
        ...(Array.isArray(pkg.taxBrackets) && pkg.taxBrackets.length > 0
          ? { taxBrackets: pkg.taxBrackets }
          : {}),
      };
      const baseForTarget = nextYearly[targetYear] ?? currentYearSettings;
      nextYearly[targetYear] = normalizePayrollSettings(mergedPatch, baseForTarget);

      if (pkg.settings) {
        summaryItems.push(
          `نرخ‌ها، مزایا و ضرایب حقوق سال ${toPersianDigits(targetYear)} به‌روزرسانی شد.`
        );
      }
      if (
        (Array.isArray(pkg.taxBrackets) && pkg.taxBrackets.length > 0) ||
        (pkg.settings?.taxBrackets && pkg.settings.taxBrackets.length > 0)
      ) {
        summaryItems.push(
          `جدول پلکانی مالیات (${toPersianDigits(nextYearly[targetYear].taxBrackets.length)} پله) جایگزین شد.`
        );
      }
    }

    let nextEmployees = currentState.employees;
    let nextTimesheets = currentState.timesheets;
    if (Array.isArray(pkg.overtimeUpdates) && pkg.overtimeUpdates.length > 0) {
      const otRes = applyEmployeeOvertimePatches(currentState, pkg.overtimeUpdates);
      nextEmployees = otRes.employees;
      nextTimesheets = otRes.timesheets;
      if (otRes.matchedEmployeesCount > 0) {
        summaryItems.push(
          `تنظیمات اضافه‌کار برای ${toPersianDigits(otRes.matchedEmployeesCount)} کارمند اعمال شد${
            otRes.updatedHoursCount > 0
              ? ` (${toPersianDigits(otRes.updatedHoursCount)} رکورد ساعت اضافه‌کار دوره)`
              : ''
          }.`
        );
      }
    }

    if (summaryItems.length === 0) {
      return {
        ok: false,
        error: 'فایل بسته به‌روزرسانی فاقد اطلاعات معتبر برای اعمال بود.',
        summaryItems: [],
      };
    }

    const activePeriodYear = currentState.selectedPeriod.year;
    const nextActiveSettings =
      nextYearly[activePeriodYear] ??
      (targetYear === activePeriodYear ? nextYearly[targetYear] : currentState.settings);

    const versionLabel =
      typeof pkg.version === 'string' && pkg.version.trim()
        ? pkg.version.trim()
        : undefined;

    if (versionLabel) {
      summaryItems.unshift(
        `بسته به‌روزرسانی نسخه ${toPersianDigits(versionLabel)} با موفقیت اعمال شد.`
      );
    }

    return {
      ok: true,
      mode: 'update-package',
      targetYear,
      versionLabel,
      summaryItems,
      nextState: {
        ...currentState,
        employees: nextEmployees,
        timesheets: nextTimesheets,
        settings: nextActiveSettings,
        yearlySettings: nextYearly,
      },
    };
  }

  // 2. Handle .xlsx / .xls / .csv spreadsheets
  let sheets: Array<{ sheetName: string; rows: string[][] }> = [];
  if (lower.endsWith('.csv') || lower.endsWith('.tsv') || lower.endsWith('.txt')) {
    const csvText = text ?? (bytes ? new TextDecoder('utf-8').decode(bytes) : '');
    sheets = [{ sheetName: fileName, rows: parseCsvRows(csvText) }];
  } else {
    if (!bytes) {
      return {
        ok: false,
        error: 'خواندن بایت‌های فایل اکسل امکان‌پذیر نبود.',
        summaryItems: [],
      };
    }
    try {
      sheets = await parseAllXlsxSheets(bytes);
    } catch (err) {
      return {
        ok: false,
        error:
          err instanceof Error
            ? err.message
            : 'فایل اکسل قابل خواندن نبود. از فرمت xlsx معتبر استفاده کنید.',
        summaryItems: [],
      };
    }
  }

  let resolvedYear = fallbackYear;
  const baseForYear = resolveSettingsForYear(
    currentState.settings,
    currentState.yearlySettings,
    resolvedYear
  );

  let parsedSettingsFields = 0;
  let mergedSettingsPatch: Partial<PayrollSettings> = {};
  let parsedTaxBrackets: TaxBracket[] = [];
  let overtimePatches: SystemUpdateEmployeeOvertimePatch[] = [];

  for (const sheet of sheets) {
    if (sheet.rows.length === 0) continue;
    const kind = classifySheetKind(sheet.sheetName, sheet.rows);

    if (kind === 'tax') {
      const brackets = parseTaxBracketsRows(sheet.rows);
      if (brackets.length > 0) {
        parsedTaxBrackets = brackets;
      }
      continue;
    }

    if (kind === 'overtime') {
      const patches = parseEmployeeOvertimeRows(sheet.rows);
      if (patches.length > 0) {
        overtimePatches = overtimePatches.concat(patches);
      }
      continue;
    }

    // Try settings key-value sheet (either explicitly classified or fallback)
    const sheetNameYearMatch = toEnglishDigits(sheet.sheetName).match(/\b(13\d{2}|14\d{2})\b/);
    const sheetFallbackYear = sheetNameYearMatch
      ? Number(sheetNameYearMatch[1])
      : resolvedYear;
    const kv = parseSettingsKeyValueRows(sheet.rows, baseForYear, sheetFallbackYear);
    if (kv.matchedFieldCount > 0) {
      resolvedYear = kv.parsedYear;
      mergedSettingsPatch = {
        ...mergedSettingsPatch,
        ...kv.settingsPatch,
        ...(kv.settingsPatch.specialContractAllowances
          ? {
              specialContractAllowances: {
                ...(mergedSettingsPatch.specialContractAllowances ??
                  baseForYear.specialContractAllowances ?? {
                    housingAllowance: baseForYear.housingAllowance,
                    foodAllowance: baseForYear.foodAllowance,
                    maritalAllowance: baseForYear.maritalAllowance,
                    childAllowance: baseForYear.childAllowancePerChild,
                    otherFixedAllowance: 0,
                    alwaysIncludeMaritalAndChild: false,
                  }),
                ...kv.settingsPatch.specialContractAllowances,
              },
            }
          : {}),
      };
      parsedSettingsFields += kv.matchedFieldCount;
    }
  }

  const summaryItems: string[] = [];
  const nextYearly = { ...(currentState.yearlySettings ?? {}) };
  const targetBaseSettings = resolveSettingsForYear(
    currentState.settings,
    nextYearly,
    resolvedYear
  );

  if (parsedSettingsFields > 0 || parsedTaxBrackets.length > 0) {
    const patchForYear: Partial<PayrollSettings> = {
      ...mergedSettingsPatch,
      ...(parsedTaxBrackets.length > 0 ? { taxBrackets: parsedTaxBrackets } : {}),
    };
    nextYearly[resolvedYear] = normalizePayrollSettings(
      patchForYear,
      targetBaseSettings
    );

    if (parsedSettingsFields > 0) {
      summaryItems.push(
        `${toPersianDigits(parsedSettingsFields)} قلم از تنظیمات، مزایا و ضرایب سال ${toPersianDigits(
          resolvedYear
        )} به‌روزرسانی شد.`
      );
    }
    if (parsedTaxBrackets.length > 0) {
      summaryItems.push(
        `جدول مالیات با ${toPersianDigits(parsedTaxBrackets.length)} پله مالیاتی جدید به‌روزرسانی شد.`
      );
    }
  }

  let nextEmployees = currentState.employees;
  let nextTimesheets = currentState.timesheets;
  if (overtimePatches.length > 0) {
    const otRes = applyEmployeeOvertimePatches(currentState, overtimePatches);
    nextEmployees = otRes.employees;
    nextTimesheets = otRes.timesheets;
    if (otRes.matchedEmployeesCount > 0) {
      summaryItems.push(
        `اطلاعات اضافه‌کار برای ${toPersianDigits(otRes.matchedEmployeesCount)} کارمند به‌روزرسانی شد${
          otRes.updatedHoursCount > 0
            ? ` (از جمله ${toPersianDigits(otRes.updatedHoursCount)} رکورد ساعت اضافه‌کار دوره جاری)`
            : ''
        }.`
      );
    }
  }

  if (summaryItems.length === 0) {
    return {
      ok: false,
      error:
        'در فایل اکسل آپلودشده کاربرگ یا ستون معتبری برای تنظیمات، مالیات یا اضافه‌کار یافت نشد. ابتدا فایل الگو را دانلود و ویرایش کنید.',
      summaryItems: [],
    };
  }

  const nextActiveSettings =
    resolvedYear === currentState.selectedPeriod.year && nextYearly[resolvedYear]
      ? nextYearly[resolvedYear]
      : currentState.settings;

  return {
    ok: true,
    mode: 'xlsx-update',
    targetYear: resolvedYear,
    summaryItems,
    nextState: {
      ...currentState,
      employees: nextEmployees,
      timesheets: nextTimesheets,
      settings: nextActiveSettings,
      yearlySettings: nextYearly,
    },
  };
}
