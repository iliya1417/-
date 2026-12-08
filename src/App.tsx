import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft,
  BarChart3,
  BookOpen,
  ClipboardEdit,
  Download,
  FileText,
  Layers,
  Lock,
  LogOut,
  Menu,
  Moon,
  Printer,
  Settings2,
  Shield,
  Sun,
  TableProperties,
  Unlock,
  Upload,
  UserCog,
  Users,
  Wallet,
  X,
} from 'lucide-react';
import type {
  AppState,
  CustomGuideItem,
  Employee,
  Loan,
  LoanStatus,
  MonthlyTimesheet,
  PageId,
  PayrollSettings,
  Period,
  SystemUser,
} from './types/payroll';
import {
  JALALI_MONTHS,
  USER_PERMISSION_ITEMS,
  applyLoanPayment,
  applyMultiTierManualSalaryUpdates,
  calculatePayrollReport,
  clonePayrollSettings,
  createEmptyTimesheet,
  formatPeriodKey,
  formatPeriodLabel,
  getAvailablePayrollYears,
  getEffectiveUserPermissions,
  getMonthFromPeriodKey,
  getPeriodDays,
  isAdminUser,
  normalizePayrollSettings,
  resolveSettingsForYear,
  resolveSpecialContractDerivedWorkDays,
  syncSpecialContractTimesheets,
  toPersianDigits,
} from './utils/payroll';
import {
  exportAppStateToJson,
  loadAppState,
  parseAppStateFromJson,
  saveAppState,
} from './utils/storage';
import { EmployeesPage } from './components/EmployeesPage';
import { PayrollDataPage } from './components/PayrollDataPage';
import {
  EmploymentDecreesPage,
  type EmploymentDecreeUpdate,
} from './components/EmploymentDecreesPage';
import {
  LoansSettingsPage,
  type LoansSettingsTab,
} from './components/LoansSettingsPage';
import { ManualSalary2Page } from './components/ManualSalary2Page';
import { SalaryTiersPage } from './components/SalaryTiersPage';
import { FinalPaymentsPage } from './components/FinalPaymentsPage';
import { MonthlyPayslipsPage } from './components/MonthlyPayslipsPage';
import { ReportsPage } from './components/ReportsPage';
import { UserManagementPage } from './components/UserManagementPage';
import { HelpGuidePage } from './components/HelpGuidePage';
import { AuthPanel } from './components/AuthModal';
import { PeriodCloseModal } from './components/PeriodCloseModal';
import { PWAInstallButton } from './components/PWAInstallButton';
import { OfflineIndicator } from './components/OfflineIndicator';
import {
  appendManualPaymentsForPeriod,
  deleteSingleManualPaymentById,
  updateSingleManualPaymentById,
  upsertManualPaymentsForPeriod,
  type ManualSalary2RowUpdate,
} from './utils/manualSalary2';
import {
  syncEmployeesTiersFromManualPayments,
  syncManualPaymentsFromEmployeesTiers,
} from './utils/tierExtraction';
import { appendEmployeeHistory } from './utils/employeeHistory';
import {
  deleteAllScannedDocuments,
  deleteScannedDocumentsForEmployee,
} from './utils/scannedDocsStorage';
import type { EmployeeContractUpdate } from './utils/xlsxImport';
import {
  closeAndRolloverFiscalPeriod,
  getNextPeriod,
  isPeriodLocked,
  switchFiscalPeriod,
  unlockFiscalPeriod,
} from './utils/periodLock';
import type { SystemUpdateApplyResult } from './utils/settingsUpdateImport';

interface NavTone {
  badge: string;
  active: string;
  icon: string;
}

const NAV_TONES: Record<
  'teal' | 'sky' | 'indigo' | 'violet' | 'amber' | 'cyan' | 'emerald' | 'blue' | 'rose',
  NavTone
> = {
  teal: {
    badge: 'bg-teal-600 text-white',
    active: 'bg-teal-50 text-teal-950 border-teal-200',
    icon: 'bg-teal-50 text-teal-700 border-teal-200',
  },
  sky: {
    badge: 'bg-sky-600 text-white',
    active: 'bg-sky-50 text-sky-950 border-sky-200',
    icon: 'bg-sky-50 text-sky-700 border-sky-200',
  },
  indigo: {
    badge: 'bg-indigo-600 text-white',
    active: 'bg-indigo-50 text-indigo-950 border-indigo-200',
    icon: 'bg-indigo-50 text-indigo-700 border-indigo-200',
  },
  violet: {
    badge: 'bg-violet-600 text-white',
    active: 'bg-violet-50 text-violet-950 border-violet-200',
    icon: 'bg-violet-50 text-violet-700 border-violet-200',
  },
  amber: {
    badge: 'bg-amber-600 text-white',
    active: 'bg-amber-50 text-amber-950 border-amber-200',
    icon: 'bg-amber-50 text-amber-700 border-amber-200',
  },
  cyan: {
    badge: 'bg-cyan-600 text-white',
    active: 'bg-cyan-50 text-cyan-950 border-cyan-200',
    icon: 'bg-cyan-50 text-cyan-700 border-cyan-200',
  },
  emerald: {
    badge: 'bg-emerald-600 text-white',
    active: 'bg-emerald-50 text-emerald-950 border-emerald-200',
    icon: 'bg-emerald-50 text-emerald-700 border-emerald-200',
  },
  blue: {
    badge: 'bg-blue-600 text-white',
    active: 'bg-blue-50 text-blue-950 border-blue-200',
    icon: 'bg-blue-50 text-blue-700 border-blue-200',
  },
  rose: {
    badge: 'bg-rose-600 text-white',
    active: 'bg-rose-50 text-rose-950 border-rose-200',
    icon: 'bg-rose-50 text-rose-700 border-rose-200',
  },
};

interface NavItem {
  id: PageId;
  step: string;
  label: string;
  subtitle: string;
  tone: keyof typeof NAV_TONES;
  icon: React.ComponentType<{ className?: string; 'aria-hidden'?: boolean }>;
}

const NAV_ITEMS: NavItem[] = [
  {
    id: 'employees',
    step: '۱',
    label: 'مشخصات کارمندان',
    subtitle: 'پرونده پرسنلی و قراردادها',
    tone: 'teal',
    icon: Users,
  },
  {
    id: 'payroll-data',
    step: '۲',
    label: 'مقدار اطلاعات',
    subtitle: 'کارکرد متغیر ماهانه و اضافه‌کاری',
    tone: 'sky',
    icon: ClipboardEdit,
  },
  {
    id: 'employment-decrees',
    step: '۳',
    label: 'احکام استخدامی',
    subtitle: 'حقوق روزانه، پایه سنوات و مبنای کارکرد',
    tone: 'indigo',
    icon: FileText,
  },
  {
    id: 'loans-settings',
    step: '۴',
    label: 'مدیریت کسورات',
    subtitle: 'وام، اقساط، بخشنامه، بیمه و مالیات',
    tone: 'violet',
    icon: Settings2,
  },
  {
    id: 'manual-salary-2',
    step: '۵',
    label: 'پرداخت حقوق دستی ۲',
    subtitle: 'جدول نام و حقوق کارمندان و اکسل',
    tone: 'amber',
    icon: TableProperties,
  },
  {
    id: 'salary-tiers',
    step: '۶',
    label: 'پرداخت ۸ ردیف حقوق',
    subtitle: 'ردیف‌های سازمانی و ورود/خروجی اکسل',
    tone: 'cyan',
    icon: Layers,
  },
  {
    id: 'final-payments',
    step: '۷',
    label: 'پرداخت نهایی کارمندان',
    subtitle: 'جمع‌بندی خالص قابل پرداخت و بانک',
    tone: 'emerald',
    icon: Wallet,
  },
  {
    id: 'payslips',
    step: '۸',
    label: 'فیش حقوقی و چاپ',
    subtitle: 'نمایش فیش ماهانه و چاپ تکی/گروهی',
    tone: 'blue',
    icon: Printer,
  },
  {
    id: 'reports',
    step: '۹',
    label: 'گزارش‌دهی و تحلیل',
    subtitle: 'لیست حقوق، تحلیل و گزارش پارامتریک',
    tone: 'teal',
    icon: BarChart3,
  },
  {
    id: 'user-management',
    step: '۱۰',
    label: 'مدیریت کاربری',
    subtitle: 'تعریف کاربران و مجوزهای دسترسی',
    tone: 'rose',
    icon: Shield,
  },
  {
    id: 'help-guide',
    step: '۱۱',
    label: 'راهنما و به‌روزرسانی',
    subtitle: 'راهنما، اسکن پرونده و بروزرسانی فایل',
    tone: 'indigo',
    icon: BookOpen,
  },
];

const THEME_STORAGE_KEY = 'persian_payroll_theme_v1';
type ThemeMode = 'light' | 'dark';

export default function App() {
  const [appState, setAppState] = useState<AppState>(() => loadAppState());
  const [theme, setTheme] = useState<ThemeMode>(() => {
    try {
      const saved = localStorage.getItem(THEME_STORAGE_KEY);
      return saved === 'dark' ? 'dark' : 'light';
    } catch {
      return 'light';
    }
  });
  const [activePage, setActivePage] = useState<PageId>('employees');
  const [loansSettingsTab, setLoansSettingsTab] = useState<LoansSettingsTab | null>(
    null
  );
  const [requestedSettingsYear, setRequestedSettingsYear] = useState<number | null>(
    null
  );
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [isAuthModalOpen, setIsAuthModalOpen] = useState(false);
  const [isPeriodCloseModalOpen, setIsPeriodCloseModalOpen] = useState(false);
  const [backupNotice, setBackupNotice] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);
  const backupFileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    saveAppState(appState);
  }, [appState]);

  useEffect(() => {
    const root = document.documentElement;
    root.classList.toggle('dark', theme === 'dark');
    root.setAttribute('data-theme', theme);
    try {
      localStorage.setItem(THEME_STORAGE_KEY, theme);
    } catch {
      // ignore storage errors
    }
  }, [theme]);

  const toggleTheme = () => {
    setTheme((prev) => (prev === 'dark' ? 'light' : 'dark'));
  };

  const currentUser = useMemo(
    () =>
      appState.currentUserId
        ? appState.users.find(
            (u) => u.id === appState.currentUserId && u.isActive
          ) ?? null
        : null,
    [appState.currentUserId, appState.users]
  );

  const isAdmin = isAdminUser(currentUser);
  const userPermissions = useMemo(
    () => getEffectiveUserPermissions(currentUser),
    [currentUser]
  );
  const {
    manageEmployees: canEmp,
    enterTimesheets: canTimesheet,
    manageLoans: canLoan,
    manageSettings: canSettings,
    enterManualSalary2: canManual2,
    enterSalaryTiers: canTiers,
    manageBackup: canBackup,
    viewReports: canReports,
  } = userPermissions;

  const grantedPermissionSummary = useMemo(() => {
    const enabled = USER_PERMISSION_ITEMS.filter(
      (item) => userPermissions[item.key]
    ).map((item) => item.label);
    return enabled.length > 0
      ? enabled.join('، ')
      : 'بدون مجوز عملیات (فقط مشاهده اولیه)';
  }, [userPermissions]);

  const periodKey = formatPeriodKey(appState.selectedPeriod);
  const activePeriodLock = appState.lockedPeriods?.[periodKey];
  const isCurrentPeriodLocked = Boolean(activePeriodLock);
  const nextPeriod = useMemo(
    () => getNextPeriod(appState.selectedPeriod),
    [appState.selectedPeriod]
  );
  const nextPeriodKey = formatPeriodKey(nextPeriod);

  const activeSettings = useMemo(
    () =>
      resolveSettingsForYear(
        appState.settings,
        appState.yearlySettings,
        appState.selectedPeriod.year
      ),
    [appState.settings, appState.yearlySettings, appState.selectedPeriod.year]
  );

  const displayEmployees = useMemo(
    () =>
      isCurrentPeriodLocked && activePeriodLock?.snapshot
        ? activePeriodLock.snapshot.employees
        : appState.employees,
    [isCurrentPeriodLocked, activePeriodLock, appState.employees]
  );

  const displaySettings = useMemo(
    () =>
      isCurrentPeriodLocked && activePeriodLock?.snapshot
        ? activePeriodLock.snapshot.settings
        : activeSettings,
    [isCurrentPeriodLocked, activePeriodLock, activeSettings]
  );

  const displayLoans = useMemo(
    () =>
      isCurrentPeriodLocked && activePeriodLock?.snapshot
        ? activePeriodLock.snapshot.loans
        : appState.loans,
    [isCurrentPeriodLocked, activePeriodLock, appState.loans]
  );

  const displayAppState = useMemo<AppState>(
    () => ({
      ...appState,
      employees: displayEmployees,
      settings: displaySettings,
      loans: displayLoans,
    }),
    [appState, displayEmployees, displaySettings, displayLoans]
  );

  const availableYears = useMemo(() => {
    const lockedYears = Object.keys(appState.lockedPeriods ?? {})
      .map((k) => Number(k.split('-')[0]))
      .filter((y) => Number.isInteger(y));
    return getAvailablePayrollYears(
      appState.yearlySettings,
      appState.selectedPeriod.year,
      lockedYears
    );
  }, [
    appState.yearlySettings,
    appState.selectedPeriod.year,
    appState.lockedPeriods,
  ]);

  const report = useMemo(
    () =>
      calculatePayrollReport(
        displayEmployees,
        appState.timesheets,
        displayLoans,
        displaySettings,
        periodKey,
        false,
        appState.manualPayments ?? []
      ),
    [
      displayEmployees,
      appState.timesheets,
      displayLoans,
      displaySettings,
      appState.manualPayments,
      periodKey,
    ]
  );

  const handleCloseFiscalPeriod = (advanceToNextMonth: boolean) => {
    if (!isAdmin || isCurrentPeriodLocked) return;
    const res = closeAndRolloverFiscalPeriod(appState, currentUser, {
      advanceToNextMonth,
    });
    if (!res) return;
    setAppState(res.nextState);
    setIsPeriodCloseModalOpen(false);
    setBackupNotice({
      type: 'success',
      message: res.didAdvance
        ? `دوره مالی ${formatPeriodLabel(res.lockedPeriodKey)} قفل شد و اطلاعات اولیه به دوره ${formatPeriodLabel(res.nextPeriodKey)} منتقل گردید (اعداد متغیر آماده ورود جدید هستند).`
        : `دوره مالی ${formatPeriodLabel(res.lockedPeriodKey)} با موفقیت قفل شد و امکان ویرایش در آن بسته شد.`,
    });
    window.setTimeout(() => setBackupNotice(null), 5000);
  };

  const handleUnlockCurrentPeriod = () => {
    if (!isAdmin || !isCurrentPeriodLocked) return;
    const unlocked = unlockFiscalPeriod(appState, periodKey, currentUser);
    if (!unlocked) return;
    setAppState(unlocked);
    setBackupNotice({
      type: 'success',
      message: `قفل دوره ${formatPeriodLabel(periodKey)} توسط مدیر سیستم باز شد و امکان ویرایش مجدد فراهم گردید.`,
    });
    window.setTimeout(() => setBackupNotice(null), 4000);
  };

  const handleSwitchPeriod = (targetPeriod: Period) => {
    setRequestedSettingsYear(null);
    setAppState((prev) => switchFiscalPeriod(prev, targetPeriod));
  };

  const handleAddEmployee = (empData: Omit<Employee, 'id'>) => {
    if (!canEmp || isCurrentPeriodLocked) return;
    const rawEmployee: Employee = {
      ...empData,
      id: `emp-${Date.now()}`,
    };
    const newEmployee = appendEmployeeHistory(null, rawEmployee, {
      action: 'created',
      summary: 'ثبت کارمند جدید در سامانه',
      actorName: currentUser?.fullName,
    });
    setAppState((prev) => ({
      ...prev,
      employees: [...prev.employees, newEmployee],
    }));
  };

  const handleUpdateEmployee = (updated: Employee) => {
    if (!canEmp || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const nextEmployees = prev.employees.map((e) =>
        e.id === updated.id
          ? appendEmployeeHistory(e, updated, {
              action: 'updated',
              summary: 'ویرایش مشخصات، قرارداد یا تنظیمات حقوق کارمند',
              actorName: currentUser?.fullName,
            })
          : e
      );
      return {
        ...prev,
        employees: nextEmployees,
        timesheets: syncSpecialContractTimesheets(
          nextEmployees,
          prev.timesheets,
          prev.manualPayments ?? [],
          periodKey
        ),
      };
    });
  };

  const handleBatchSaveDecrees = (updates: EmploymentDecreeUpdate[]) => {
    if (!canEmp || isCurrentPeriodLocked || updates.length === 0) return;
    setAppState((prev) => {
      const updateMap = new Map(updates.map((u) => [u.employeeId, u]));
      const nextEmployees = prev.employees.map((emp) => {
        const upd = updateMap.get(emp.id);
        if (!upd) return emp;
        const nextEmp: Employee = {
          ...emp,
          contractBaseSalary: upd.baseMonthlySalary,
          baseMonthlySalary: emp.baseMonthlySalary,
          seniorityAllowance: upd.seniorityAllowance,
          dailySeniority: upd.dailySeniority,
          dailyFee: upd.dailyFee,
          manualOneDayPay: upd.manualOneDayPay,
          decreeRegistered: upd.decreeRegistered ?? true,
          overtimeCalculationBase: upd.overtimeCalculationBase,
          customOvertimeBase: upd.customOvertimeBase,
          insuranceBaseCap: upd.insuranceBaseCap,
          salaryCalculationMode: upd.salaryCalculationMode,
          allowanceFlags: upd.allowanceFlags,
        };
        return appendEmployeeHistory(emp, nextEmp, {
          action: 'salary-updated',
          summary:
            nextEmp.decreeRegistered === false
              ? 'تغییر وضعیت حکم استخدامی به عدم ثبت'
              : 'ثبت و بروزرسانی حکم استخدامی (پایه سنوات یا محاسبه مبنای محاسبه کارکرد)',
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        employees: nextEmployees,
        timesheets: syncSpecialContractTimesheets(
          nextEmployees,
          prev.timesheets,
          prev.manualPayments ?? [],
          periodKey
        ),
      };
    });
  };

  const handleSetDecreeRegistration = (
    employeeId: string,
    registered: boolean
  ) => {
    if (!canEmp || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const nextEmployees = prev.employees.map((emp) => {
        if (emp.id !== employeeId) return emp;
        if ((emp.decreeRegistered !== false) === registered) return emp;
        const nextEmp: Employee = {
          ...emp,
          decreeRegistered: registered,
        };
        return appendEmployeeHistory(emp, nextEmp, {
          action: 'salary-updated',
          summary: registered
            ? 'تایید و ثبت حکم استخدامی'
            : 'عدم ثبت حکم استخدامی',
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        employees: nextEmployees,
        timesheets: syncSpecialContractTimesheets(
          nextEmployees,
          prev.timesheets,
          prev.manualPayments ?? [],
          periodKey
        ),
      };
    });
  };

  const handleBatchUpdateSalaries = (
    salaryDrafts: Record<string, ReadonlyArray<string | number>>,
    customTierDrafts?: Record<string, Record<string, string | number>>
  ) => {
    if (!canTiers || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const nextList = applyMultiTierManualSalaryUpdates(
        prev.employees,
        salaryDrafts,
        customTierDrafts
      );
      const changedIds = Array.from(
        new Set([
          ...Object.keys(salaryDrafts),
          ...Object.keys(customTierDrafts ?? {}),
        ])
      );
      const nextManualPayments = syncManualPaymentsFromEmployeesTiers(
        prev.manualPayments ?? [],
        periodKey,
        nextList,
        changedIds
      );
      const prevMap = new Map(prev.employees.map((e) => [e.id, e]));
      const historyEmployees = nextList.map((nextEmp) => {
        const prevEmp = prevMap.get(nextEmp.id) ?? null;
        return appendEmployeeHistory(prevEmp, nextEmp, {
          action: 'salary-updated',
          summary: 'بروزرسانی حقوق در جدول ۸ ردیف سازمانی',
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        manualPayments: nextManualPayments,
        employees: historyEmployees,
        timesheets: syncSpecialContractTimesheets(
          historyEmployees,
          prev.timesheets,
          nextManualPayments,
          periodKey
        ),
      };
    });
  };

  const handleImportEmployees = (updatedEmployees: Employee[]) => {
    if (!canTiers || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const prevMap = new Map(prev.employees.map((e) => [e.id, e]));
      if (canEmp) {
        const nextManualPayments = syncManualPaymentsFromEmployeesTiers(
          prev.manualPayments ?? [],
          periodKey,
          updatedEmployees
        );
        const historyEmployees = updatedEmployees.map((nextEmp) =>
          appendEmployeeHistory(prevMap.get(nextEmp.id) ?? null, nextEmp, {
            action: 'imported-excel',
            summary: 'بروزرسانی اطلاعات حقوق از طریق اکسل ردیف‌های سازمانی',
            actorName: currentUser?.fullName,
          })
        );
        return {
          ...prev,
          manualPayments: nextManualPayments,
          employees: historyEmployees,
          timesheets: syncSpecialContractTimesheets(
            historyEmployees,
            prev.timesheets,
            nextManualPayments,
            periodKey
          ),
        };
      }
      const byId = new Map(updatedEmployees.map((u) => [u.id, u]));
      const mergedEmployees = prev.employees.map((existing) => {
        const next = byId.get(existing.id);
        if (!next) return existing;
        const merged: Employee = {
          ...existing,
          baseMonthlySalary: next.baseMonthlySalary,
          manualSalaries: next.manualSalaries,
          customTierAmounts: next.customTierAmounts,
        };
        return appendEmployeeHistory(existing, merged, {
          action: 'imported-excel',
          summary: 'بروزرسانی مبالغ حقوق از فایل اکسل',
          actorName: currentUser?.fullName,
        });
      });
      const nextManualPayments = syncManualPaymentsFromEmployeesTiers(
        prev.manualPayments ?? [],
        periodKey,
        mergedEmployees
      );
      return {
        ...prev,
        manualPayments: nextManualPayments,
        employees: mergedEmployees,
        timesheets: syncSpecialContractTimesheets(
          mergedEmployees,
          prev.timesheets,
          nextManualPayments,
          periodKey
        ),
      };
    });
  };

  const handleImportEmployeesBatch = (nextEmployees: Employee[]) => {
    if (!canEmp || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const prevMap = new Map(prev.employees.map((e) => [e.id, e]));
      const historyEmployees = nextEmployees.map((nextEmp) => {
        const prevEmp = prevMap.get(nextEmp.id) ?? null;
        return appendEmployeeHistory(prevEmp, nextEmp, {
          action: prevEmp ? 'imported-excel' : 'created',
          summary: prevEmp
            ? 'بروزرسانی مشخصات کارمند از فایل اکسل'
            : 'ایجاد کارمند جدید از طریق ورود اکسل',
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        employees: historyEmployees,
        timesheets: syncSpecialContractTimesheets(
          historyEmployees,
          prev.timesheets,
          prev.manualPayments ?? [],
          periodKey
        ),
      };
    });
  };

  const handleUpsertManualSalary2 = (updates: ManualSalary2RowUpdate[]) => {
    if (!canManual2 || isCurrentPeriodLocked || updates.length === 0) return;
    setAppState((prev) => {
      const nextManualPayments = upsertManualPaymentsForPeriod(
        prev.manualPayments ?? [],
        periodKey,
        updates
      );
      const clearedIds = updates
        .filter((u) => u.amount <= 0)
        .map((u) => u.employeeId);
      const syncedEmployees = syncEmployeesTiersFromManualPayments(
        prev.employees,
        nextManualPayments,
        periodKey,
        clearedIds
      );
      const prevMap = new Map(prev.employees.map((e) => [e.id, e]));
      const updateMap = new Map(updates.map((u) => [u.employeeId, u]));
      const historyEmployees = syncedEmployees.map((nextEmp) => {
        const upd = updateMap.get(nextEmp.id);
        const unitNote = upd?.unitType?.trim()
          ? ` — محل خدمت: ${upd.unitType.trim()}`
          : '';
        return appendEmployeeHistory(prevMap.get(nextEmp.id) ?? null, nextEmp, {
          action: 'salary-updated',
          summary: `ثبت/تغییر پرداخت حقوق دستی دوره ${toPersianDigits(periodKey)}${unitNote}`,
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        manualPayments: nextManualPayments,
        employees: historyEmployees,
        timesheets: syncSpecialContractTimesheets(
          historyEmployees,
          prev.timesheets,
          nextManualPayments,
          periodKey
        ),
      };
    });
  };

  const handleAddManualSalary2Payments = (updates: ManualSalary2RowUpdate[]) => {
    if (!canManual2 || isCurrentPeriodLocked || updates.length === 0) return;
    setAppState((prev) => {
      const nextManualPayments = appendManualPaymentsForPeriod(
        prev.manualPayments ?? [],
        periodKey,
        updates
      );
      const syncedEmployees = syncEmployeesTiersFromManualPayments(
        prev.employees,
        nextManualPayments,
        periodKey
      );
      const prevMap = new Map(prev.employees.map((e) => [e.id, e]));
      const updateMap = new Map(updates.map((u) => [u.employeeId, u]));
      const historyEmployees = syncedEmployees.map((nextEmp) => {
        const upd = updateMap.get(nextEmp.id);
        if (!upd) return nextEmp;
        const unitNote = upd.unitType?.trim()
          ? ` — محل خدمت: ${upd.unitType.trim()}`
          : '';
        return appendEmployeeHistory(prevMap.get(nextEmp.id) ?? null, nextEmp, {
          action: 'salary-updated',
          summary: `افزودن ردیف پرداخت حقوق دستی دوره ${toPersianDigits(periodKey)}${unitNote}`,
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        manualPayments: nextManualPayments,
        employees: historyEmployees,
        timesheets: syncSpecialContractTimesheets(
          historyEmployees,
          prev.timesheets,
          nextManualPayments,
          periodKey
        ),
      };
    });
  };

  const handleUpdateManualSalary2PaymentById = (
    paymentId: string,
    patch: {
      amount: number;
      mode: 'additional' | 'override';
      unitType?: string;
      description: string;
    }
  ) => {
    if (!canManual2 || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const target = (prev.manualPayments ?? []).find((p) => p.id === paymentId);
      const nextManualPayments = updateSingleManualPaymentById(
        prev.manualPayments ?? [],
        paymentId,
        patch
      );
      const clearedIds =
        target && patch.amount <= 0 ? [target.employeeId] : [];
      const syncedEmployees = syncEmployeesTiersFromManualPayments(
        prev.employees,
        nextManualPayments,
        periodKey,
        clearedIds
      );
      const prevMap = new Map(prev.employees.map((e) => [e.id, e]));
      const historyEmployees = syncedEmployees.map((nextEmp) => {
        if (!target || nextEmp.id !== target.employeeId) return nextEmp;
        const unitNote = patch.unitType?.trim()
          ? ` — محل خدمت: ${patch.unitType.trim()}`
          : '';
        return appendEmployeeHistory(prevMap.get(nextEmp.id) ?? null, nextEmp, {
          action: 'salary-updated',
          summary: `ویرایش ردیف پرداخت حقوق دستی دوره ${toPersianDigits(periodKey)}${unitNote}`,
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        manualPayments: nextManualPayments,
        employees: historyEmployees,
        timesheets: syncSpecialContractTimesheets(
          historyEmployees,
          prev.timesheets,
          nextManualPayments,
          periodKey
        ),
      };
    });
  };

  const handleDeleteManualSalary2PaymentById = (paymentId: string) => {
    if (!canManual2 || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const target = (prev.manualPayments ?? []).find((p) => p.id === paymentId);
      const nextManualPayments = deleteSingleManualPaymentById(
        prev.manualPayments ?? [],
        paymentId
      );
      const syncedEmployees = syncEmployeesTiersFromManualPayments(
        prev.employees,
        nextManualPayments,
        periodKey,
        target ? [target.employeeId] : []
      );
      const prevMap = new Map(prev.employees.map((e) => [e.id, e]));
      const historyEmployees = syncedEmployees.map((nextEmp) => {
        if (!target || nextEmp.id !== target.employeeId) return nextEmp;
        const unitNote = target.unitType?.trim()
          ? ` (${target.unitType.trim()})`
          : '';
        return appendEmployeeHistory(prevMap.get(nextEmp.id) ?? null, nextEmp, {
          action: 'salary-updated',
          summary: `حذف ردیف پرداخت حقوق دستی دوره ${toPersianDigits(periodKey)}${unitNote}`,
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        manualPayments: nextManualPayments,
        employees: historyEmployees,
        timesheets: syncSpecialContractTimesheets(
          historyEmployees,
          prev.timesheets,
          nextManualPayments,
          periodKey
        ),
      };
    });
  };

  const handleToggleEmployeeActive = (id: string) => {
    if (!canEmp || isCurrentPeriodLocked) return;
    setAppState((prev) => ({
      ...prev,
      employees: prev.employees.map((e) => {
        if (e.id !== id) return e;
        const toggled: Employee = { ...e, isActive: !e.isActive };
        return appendEmployeeHistory(e, toggled, {
          action: 'status-changed',
          summary: toggled.isActive
            ? 'فعال‌سازی وضعیت کارمند'
            : 'غیرفعال‌سازی وضعیت کارمند',
          actorName: currentUser?.fullName,
        });
      }),
    }));
  };

  const handleDeleteEmployee = (id: string) => {
    if (!isAdmin || isCurrentPeriodLocked) return;
    setAppState((prev) => ({
      ...prev,
      employees: prev.employees.filter((e) => e.id !== id),
      timesheets: prev.timesheets.filter((t) => t.employeeId !== id),
      loans: prev.loans.filter((l) => l.employeeId !== id),
      manualPayments: (prev.manualPayments ?? []).filter(
        (p) => p.employeeId !== id
      ),
    }));
    void deleteScannedDocumentsForEmployee(id);
  };

  const handleDeleteAllEmployees = () => {
    if (!isAdmin || isCurrentPeriodLocked) return;
    setAppState((prev) => ({
      ...prev,
      employees: [],
      timesheets: [],
      loans: [],
      manualPayments: [],
    }));
    void deleteAllScannedDocuments();
  };

  const handleUpsertTimesheet = (timesheet: MonthlyTimesheet) => {
    if (!canTimesheet || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const exists = prev.timesheets.some((t) => t.id === timesheet.id);
      return {
        ...prev,
        timesheets: exists
          ? prev.timesheets.map((t) => (t.id === timesheet.id ? timesheet : t))
          : [...prev.timesheets, timesheet],
      };
    });
  };

  const handleBatchUpsertTimesheets = (timesheets: MonthlyTimesheet[]) => {
    if (!canTimesheet || isCurrentPeriodLocked || timesheets.length === 0) return;
    setAppState((prev) => {
      const nextMap = new Map(prev.timesheets.map((t) => [t.id, t]));
      for (const ts of timesheets) {
        nextMap.set(ts.id, ts);
      }
      return {
        ...prev,
        timesheets: Array.from(nextMap.values()),
      };
    });
  };

  const handleApplyContractUpdates = (updates: EmployeeContractUpdate[]) => {
    if (!canEmp || isCurrentPeriodLocked || updates.length === 0) return;
    setAppState((prev) => {
      const byId = new Map(updates.map((u) => [u.employeeId, u]));
      const nextEmployees = prev.employees.map((emp) => {
        const upd = byId.get(emp.id);
        if (!upd) return emp;
        const nextEmp: Employee = {
          ...emp,
          employmentType: upd.employmentType,
          customContractTitle:
            upd.employmentType === 'custom'
              ? upd.customContractTitle ?? emp.customContractTitle ?? ''
              : '',
        };
        return appendEmployeeHistory(emp, nextEmp, {
          action: 'imported-excel',
          summary: 'بروزرسانی نوع قرارداد از فایل اکسل',
          actorName: currentUser?.fullName,
        });
      });
      return {
        ...prev,
        employees: nextEmployees,
        timesheets: syncSpecialContractTimesheets(
          nextEmployees,
          prev.timesheets,
          prev.manualPayments ?? [],
          periodKey
        ),
      };
    });
  };

  const handleImportReportData = (payload: {
    updatedEmployees: Employee[];
    timesheetsToUpsert: MonthlyTimesheet[];
  }) => {
    if (isCurrentPeriodLocked || (!isAdmin && !canEmp && !canTimesheet)) return;
    setAppState((prev) => {
      const canEditContracts = isAdmin || canEmp;
      const canEditTimesheets = isAdmin || canTimesheet;
      const prevMap = new Map(prev.employees.map((e) => [e.id, e]));
      const nextEmployees = canEditContracts
        ? payload.updatedEmployees.map((nextEmp) => {
            const prevEmp = prevMap.get(nextEmp.id) ?? null;
            return appendEmployeeHistory(prevEmp, nextEmp, {
              action: 'imported-excel',
              summary: 'بروزرسانی نوع قرارداد و مشخصات از ورود گزارش اکسل',
              actorName: currentUser?.fullName,
            });
          })
        : prev.employees;

      const tsMap = new Map(prev.timesheets.map((t) => [t.id, t]));
      if (canEditTimesheets) {
        for (const ts of payload.timesheetsToUpsert) {
          tsMap.set(ts.id, ts);
        }
      }

      return {
        ...prev,
        employees: nextEmployees,
        timesheets: syncSpecialContractTimesheets(
          nextEmployees,
          Array.from(tsMap.values()),
          prev.manualPayments ?? [],
          periodKey
        ),
      };
    });
  };

  const handleFillStandardMonth = () => {
    if (!canTimesheet || isCurrentPeriodLocked) return;
    const standardDays = getPeriodDays(getMonthFromPeriodKey(periodKey));
    setAppState((prev) => {
      const nextTimesheets = [...prev.timesheets];
      const periodManualPayments = prev.manualPayments ?? [];
      for (const emp of prev.employees) {
        if (!emp.isActive) continue;
        let resolvedDays = 0;
        const tsId = `${emp.id}__${periodKey}`;
        const idx = nextTimesheets.findIndex((t) => t.id === tsId);
        if (
          emp.employmentType === 'article-28' ||
          emp.employmentType === 'sherkati-soroush'
        ) {
          resolvedDays = standardDays;
          const derived = resolveSpecialContractDerivedWorkDays(
            emp,
            periodManualPayments,
            periodKey,
            idx >= 0 ? nextTimesheets[idx].enteredSalary ?? 0 : 0
          );
          if (derived.hasValidCalculation) {
            resolvedDays = derived.roundedWorkingDays;
          }
        }
        if (idx >= 0) {
          nextTimesheets[idx] = {
            ...nextTimesheets[idx],
            workingDays: resolvedDays,
            absentDays: 0,
          };
        } else {
          nextTimesheets.push({
            ...createEmptyTimesheet(emp.id, periodKey),
            workingDays: resolvedDays,
          });
        }
      }
      return {
        ...prev,
        timesheets: nextTimesheets,
      };
    });
  };

  const handleAddLoan = (loanData: Omit<Loan, 'id' | 'createdAt'>) => {
    if (!canLoan || isCurrentPeriodLocked) return;
    const newLoan: Loan = {
      ...loanData,
      id: `loan-${Date.now()}`,
      createdAt: `${toPersianDigits(appState.selectedPeriod.year)}/${toPersianDigits(
        String(appState.selectedPeriod.month).padStart(2, '0')
      )}/01`,
    };
    setAppState((prev) => ({
      ...prev,
      loans: [...prev.loans, newLoan],
    }));
  };

  const handleUpdateLoan = (updatedLoan: Loan) => {
    if (!canLoan || isCurrentPeriodLocked) return;
    setAppState((prev) => ({
      ...prev,
      loans: prev.loans.map((l) => (l.id === updatedLoan.id ? updatedLoan : l)),
    }));
  };

  const handlePayLoan = (loanId: string, amount: number) => {
    if (!canLoan || isCurrentPeriodLocked || amount <= 0) return;
    setAppState((prev) => ({
      ...prev,
      loans: prev.loans.map((l) =>
        l.id === loanId ? applyLoanPayment(l, amount).updatedLoan : l
      ),
    }));
  };

  const handleUpdateLoanStatus = (loanId: string, status: LoanStatus) => {
    if (!canLoan || isCurrentPeriodLocked) return;
    setAppState((prev) => ({
      ...prev,
      loans: prev.loans.map((l) => (l.id === loanId ? { ...l, status } : l)),
    }));
  };

  const handleRecordLoanInstallment = (loanId: string) => {
    if (!canLoan || isCurrentPeriodLocked) return;
    setAppState((prev) => ({
      ...prev,
      loans: prev.loans.map((l) => {
        if (l.id !== loanId || l.status === 'settled') return l;
        return applyLoanPayment(l, l.monthlyInstallment).updatedLoan;
      }),
    }));
  };

  const handleDeleteLoan = (loanId: string) => {
    if (!canLoan || isCurrentPeriodLocked) return;
    setAppState((prev) => ({
      ...prev,
      loans: prev.loans.filter((l) => l.id !== loanId),
    }));
  };

  const handleUpdateSettings = (settings: PayrollSettings) => {
    if (!canSettings || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const normalized = normalizePayrollSettings(settings, prev.settings);
      const currentYear = prev.selectedPeriod.year;
      return {
        ...prev,
        settings: normalized,
        yearlySettings: {
          ...(prev.yearlySettings ?? {}),
          [currentYear]: clonePayrollSettings(normalized),
        },
      };
    });
  };

  const handleSaveYearSettings = (
    targetYear: number,
    nextSettings: PayrollSettings,
    options?: { activateYear?: boolean; navigateToFinalPayments?: boolean }
  ) => {
    if (!canSettings || isCurrentPeriodLocked) return;
    setAppState((prev) => {
      const normalized = normalizePayrollSettings(nextSettings, prev.settings);
      const prevYear = prev.selectedPeriod.year;
      const shouldActivate =
        Boolean(options?.activateYear) && targetYear !== prevYear;
      const nextYearly: Record<number, PayrollSettings> = {
        ...(prev.yearlySettings ?? {}),
      };
      if (!nextYearly[prevYear]) {
        nextYearly[prevYear] = clonePayrollSettings(
          resolveSettingsForYear(prev.settings, prev.yearlySettings, prevYear)
        );
      }
      nextYearly[targetYear] = clonePayrollSettings(normalized);

      const nextPeriod = shouldActivate
        ? { ...prev.selectedPeriod, year: targetYear }
        : prev.selectedPeriod;
      const nextPeriodKey = formatPeriodKey(nextPeriod);
      const nextEmployees = shouldActivate
        ? syncEmployeesTiersFromManualPayments(
            prev.employees,
            prev.manualPayments ?? [],
            nextPeriodKey
          )
        : prev.employees;

      return {
        ...prev,
        selectedPeriod: nextPeriod,
        employees: nextEmployees,
        timesheets: syncSpecialContractTimesheets(
          nextEmployees,
          prev.timesheets,
          prev.manualPayments ?? [],
          nextPeriodKey
        ),
        settings:
          targetYear === nextPeriod.year
            ? clonePayrollSettings(normalized)
            : prev.settings,
        yearlySettings: nextYearly,
      };
    });
    if (options?.navigateToFinalPayments) {
      setLoansSettingsTab(null);
      setActivePage('final-payments');
      setMobileMenuOpen(false);
    }
  };

  const handleAddUser = (userData: Omit<SystemUser, 'id' | 'createdAt'>) => {
    if (!isAdmin) return;
    const newUser: SystemUser = {
      ...userData,
      id: `user-${Date.now()}`,
      createdAt: `${appState.selectedPeriod.year}/${String(
        appState.selectedPeriod.month
      ).padStart(2, '0')}/01`,
    };
    setAppState((prev) => ({
      ...prev,
      users: [...prev.users, newUser],
    }));
  };

  const handleUpdateUser = (updatedUser: SystemUser) => {
    if (!isAdmin) return;
    setAppState((prev) => ({
      ...prev,
      users: prev.users.map((u) => (u.id === updatedUser.id ? updatedUser : u)),
    }));
  };

  const handleDeleteUser = (userId: string) => {
    if (!isAdmin || userId === appState.currentUserId) return;
    setAppState((prev) => ({
      ...prev,
      users: prev.users.filter((u) => u.id !== userId),
    }));
  };

  const handleLogin = (user: SystemUser) => {
    setAppState((prev) => ({
      ...prev,
      currentUserId: user.id,
    }));
    setIsAuthModalOpen(false);
  };

  const handleLogout = () => {
    setAppState((prev) => ({
      ...prev,
      currentUserId: null,
    }));
    setActivePage('employees');
    setLoansSettingsTab(null);
    setMobileMenuOpen(false);
  };

  const handleImportState = (imported: AppState) => {
    if (!canBackup || (isCurrentPeriodLocked && !isAdmin)) return;
    const importedPeriodKey = formatPeriodKey(imported.selectedPeriod);
    const importedLocked = isPeriodLocked(
      imported.lockedPeriods,
      importedPeriodKey
    );
    const syncedEmployees = importedLocked
      ? imported.employees
      : syncEmployeesTiersFromManualPayments(
          imported.employees,
          imported.manualPayments ?? [],
          importedPeriodKey
        );
    setAppState({
      ...imported,
      employees: syncedEmployees,
      timesheets: importedLocked
        ? imported.timesheets
        : syncSpecialContractTimesheets(
            syncedEmployees,
            imported.timesheets,
            imported.manualPayments ?? [],
            importedPeriodKey
          ),
      users:
        Array.isArray(imported.users) && imported.users.length > 0
          ? imported.users
          : appState.users,
      currentUserId: appState.currentUserId,
      parametricTemplates: Array.isArray(imported.parametricTemplates)
        ? imported.parametricTemplates
        : appState.parametricTemplates ?? [],
      customGuideNotes: Array.isArray(imported.customGuideNotes)
        ? imported.customGuideNotes
        : appState.customGuideNotes ?? [],
    });
  };

  const handleSaveCustomGuideNote = (note: CustomGuideItem) => {
    setAppState((prev) => ({
      ...prev,
      customGuideNotes: [
        note,
        ...(prev.customGuideNotes ?? []).filter((item) => item.id !== note.id),
      ],
    }));
  };

  const handleDeleteCustomGuideNote = (noteId: string) => {
    setAppState((prev) => ({
      ...prev,
      customGuideNotes: (prev.customGuideNotes ?? []).filter(
        (item) => item.id !== noteId
      ),
    }));
  };

  const canManageSystemUpdates = Boolean(
    (isAdmin || canSettings || canBackup) && (!isCurrentPeriodLocked || isAdmin)
  );

  const handleApplySystemUpdate = (
    result: SystemUpdateApplyResult
  ): { ok: boolean; error?: string } => {
    if (!canManageSystemUpdates) {
      return {
        ok: false,
        error: isCurrentPeriodLocked
          ? 'دوره جاری قفل شده است. ابتدا دوره را باز کنید یا با حساب مدیر وارد شوید.'
          : 'شما مجوز به‌روزرسانی تنظیمات یا نسخه سامانه را ندارید.',
      };
    }
    if (!result.ok || !result.nextState) {
      return {
        ok: false,
        error: result.error ?? 'فایل انتخاب‌شده معتبر نیست.',
      };
    }
    const loadedYear =
      result.targetYear ?? result.nextState.selectedPeriod.year;
    if (result.mode === 'full-backup') {
      if (!canBackup && !isAdmin) {
        return {
          ok: false,
          error: 'برای بارگذاری فایل نسخه کامل سامانه، مجوز پشتیبان‌گیری الزامی است.',
        };
      }
      handleImportState(result.nextState);
      setRequestedSettingsYear(loadedYear);
      setLoansSettingsTab('settings');
      return { ok: true };
    }

    const updatedPeriodKey = formatPeriodKey(result.nextState.selectedPeriod);
    const updatedLocked = isPeriodLocked(
      result.nextState.lockedPeriods,
      updatedPeriodKey
    );
    setAppState((prev) => ({
      ...result.nextState!,
      timesheets: updatedLocked
        ? result.nextState!.timesheets
        : syncSpecialContractTimesheets(
            result.nextState!.employees,
            result.nextState!.timesheets,
            result.nextState!.manualPayments ?? [],
            updatedPeriodKey
          ),
      users:
        Array.isArray(result.nextState!.users) &&
        result.nextState!.users.length > 0
          ? result.nextState!.users
          : prev.users,
      currentUserId: prev.currentUserId,
    }));
    setRequestedSettingsYear(loadedYear);
    setLoansSettingsTab('settings');
    return { ok: true };
  };

  const handleHeaderBackupDownload = () => {
    if (!canBackup) return;
    const json = exportAppStateToJson(appState);
    const blob = new Blob([json], { type: 'application/json;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `lak-payroll-backup-${periodKey}.json`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    window.setTimeout(() => {
      try {
        URL.revokeObjectURL(url);
      } catch {
        // ignore
      }
    }, 2500);
    setBackupNotice({
      type: 'success',
      message: `فایل پشتیبان کامل دوره ${toPersianDigits(periodKey)} با موفقیت ذخیره شد.`,
    });
    window.setTimeout(() => setBackupNotice(null), 3500);
  };

  const handleHeaderBackupRestore = (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file || !canBackup) return;
    const reader = new FileReader();
    reader.onload = () => {
      const result = parseAppStateFromJson(String(reader.result));
      if (!result.state) {
        setBackupNotice({
          type: 'error',
          message: result.error ?? 'ساختار فایل پشتیبان معتبر نیست.',
        });
        return;
      }
      handleImportState(result.state);
      setBackupNotice({
        type: 'success',
        message: 'اطلاعات فایل بکاپ با موفقیت در کل سامانه بازیابی شد.',
      });
      window.setTimeout(() => setBackupNotice(null), 3500);
    };
    reader.readAsText(file);
  };

  const currentNav = NAV_ITEMS.find((n) => n.id === activePage) ?? NAV_ITEMS[0];

  const selectPage = (
    pageId: PageId,
    requestedTabForLoansSettings?: LoansSettingsTab
  ) => {
    if (pageId !== 'loans-settings') {
      setLoansSettingsTab(null);
    } else if (requestedTabForLoansSettings) {
      setLoansSettingsTab(requestedTabForLoansSettings);
    }
    setActivePage(pageId);
    setMobileMenuOpen(false);
  };

  const openUsersManagement = () => {
    setLoansSettingsTab(null);
    setActivePage('user-management');
    setMobileMenuOpen(false);
  };

  if (!currentUser) {
    return (
      <div className="relative">
        <div className="fixed top-4 left-4 z-50 flex items-center gap-2">
          <PWAInstallButton />
          <button
            type="button"
            onClick={toggleTheme}
            aria-pressed={theme === 'dark'}
            aria-label="تغییر زمینه روز و شب"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium bg-white border border-slate-200 text-slate-700 hover:bg-slate-100 rounded-md shadow-sm transition-colors"
          >
            {theme === 'dark' ? (
              <>
                <Sun className="w-3.5 h-3.5 text-amber-500" aria-hidden="true" />
                <span>زمینه روز</span>
              </>
            ) : (
              <>
                <Moon className="w-3.5 h-3.5 text-indigo-600" aria-hidden="true" />
                <span>زمینه شب</span>
              </>
            )}
          </button>
        </div>
        <AuthPanel
          mode="page"
          companyName={activeSettings.companyName}
          users={appState.users}
          currentUser={null}
          onLogin={handleLogin}
        />
        <OfflineIndicator />
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col lg:flex-row">
      {/* Desktop Sidebar */}
      <aside
        className="hidden lg:flex lg:flex-col lg:w-60 lg:shrink-0 bg-white border-l border-slate-200 min-h-screen no-print"
        aria-label="منوی اصلی سامانه"
      >
        <div className="px-4 py-3 border-b border-slate-200 bg-gradient-to-l from-teal-50/80 to-white flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-lg bg-teal-700 text-white flex items-center justify-center shrink-0 shadow-2xs">
            <Wallet className="w-4 h-4" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <div className="text-sm font-bold text-slate-900 tracking-tight truncate">
              شرکت مهندسی لک
            </div>
            <div className="text-[11px] text-teal-800 font-medium truncate">
              سامانه حقوق و دستمزد
            </div>
          </div>
        </div>

        <nav className="flex-1 p-2.5 space-y-1 overflow-y-auto">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const isActive = activePage === item.id;
            const tone = NAV_TONES[item.tone];
            return (
              <button
                key={item.id}
                type="button"
                title={item.subtitle}
                onClick={() => selectPage(item.id)}
                aria-current={isActive ? 'page' : undefined}
                className={`w-full flex items-center gap-2.5 px-2.5 py-1.5 rounded-lg text-right border transition-colors duration-100 ${
                  isActive
                    ? `${tone.active} shadow-2xs`
                    : 'text-slate-700 hover:bg-slate-50 border-transparent'
                }`}
              >
                <span
                  className={`w-6 h-6 rounded-md flex items-center justify-center shrink-0 border transition-colors ${
                    isActive
                      ? `${tone.badge} border-transparent`
                      : tone.icon
                  }`}
                >
                  <Icon className="w-3.5 h-3.5" aria-hidden={true} />
                </span>
                <span className="text-[12.5px] font-semibold truncate">
                  {item.step}. {item.label}
                </span>
              </button>
            );
          })}
        </nav>

        <div className="p-2.5 border-t border-slate-200 space-y-2">
          {/* Backup & Restore Controls placed neatly alongside System Admin card */}
          <input
            ref={backupFileInputRef}
            type="file"
            accept="application/json,.json"
            onChange={handleHeaderBackupRestore}
            className="hidden"
            aria-label="انتخاب فایل بکاپ برای بازیابی"
          />
          <div className="bg-slate-50/90 border border-slate-200 rounded-lg p-2.5 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <div className="min-w-0">
                <div className="text-xs font-bold text-slate-900 truncate">
                  {currentUser.fullName}
                </div>
                <div
                  className={`mt-0.5 inline-flex items-center gap-1 text-[10.5px] font-medium ${
                    isAdmin ? 'text-teal-800' : 'text-amber-700'
                  }`}
                >
                  <Shield className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>{isAdmin ? 'مدیر سیستم' : 'دسترسی سفارشی'}</span>
                </div>
              </div>
              <div className="flex items-center gap-1 shrink-0">
                <button
                  type="button"
                  onClick={() => setIsAuthModalOpen(true)}
                  title="تغییر کاربر"
                  className="p-1.5 text-slate-600 bg-white border border-slate-200 hover:bg-slate-100 rounded transition-colors"
                >
                  <UserCog className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
                <button
                  type="button"
                  onClick={handleLogout}
                  title="خروج از حساب"
                  aria-label="خروج از حساب کاربری"
                  className="p-1.5 text-rose-700 bg-white border border-slate-200 hover:bg-rose-50 rounded transition-colors"
                >
                  <LogOut className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-1.5">
              <button
                type="button"
                disabled={!canBackup}
                onClick={handleHeaderBackupDownload}
                title="دریافت فایل پشتیبان کامل سامانه (JSON)"
                className="inline-flex items-center justify-center gap-1 px-2 py-1 text-[11px] font-medium text-teal-800 bg-teal-50 hover:bg-teal-100 border border-teal-200 disabled:opacity-45 disabled:cursor-not-allowed rounded transition-colors whitespace-nowrap"
              >
                <Download className="w-3 h-3 shrink-0" aria-hidden="true" />
                <span>بکاپ</span>
              </button>
              <button
                type="button"
                disabled={!canBackup}
                onClick={() => backupFileInputRef.current?.click()}
                title="بازیابی اطلاعات سامانه از فایل بکاپ"
                className="inline-flex items-center justify-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 disabled:opacity-45 disabled:cursor-not-allowed rounded transition-colors whitespace-nowrap"
              >
                <Upload className="w-3 h-3 shrink-0" aria-hidden="true" />
                <span>بازیابی</span>
              </button>
            </div>

            {isAdmin && (
              <button
                type="button"
                onClick={openUsersManagement}
                className="w-full text-[11px] font-medium text-indigo-800 hover:text-indigo-950 text-right pt-1.5 border-t border-slate-200"
              >
                مدیریت کاربران ({toPersianDigits(appState.users.length)} کاربر)
              </button>
            )}
          </div>
        </div>
      </aside>

      {/* Mobile Drawer Overlay */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex no-print">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={() => setMobileMenuOpen(false)}
            aria-hidden="true"
          />
          <aside className="relative w-72 max-w-[85vw] bg-white border-l border-slate-200 h-full flex flex-col z-10">
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <span className="text-base font-bold text-slate-900">
                شرکت مهندسی لک
              </span>
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                aria-label="بستن منو"
                className="p-1.5 text-slate-500 hover:text-slate-800 rounded"
              >
                <X className="w-5 h-5" aria-hidden="true" />
              </button>
            </div>
            <nav className="flex-1 p-3 space-y-1">
              {NAV_ITEMS.map((item) => {
                const Icon = item.icon;
                const isActive = activePage === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => selectPage(item.id)}
                    className={`w-full flex items-center gap-3 px-3.5 py-3 rounded-md text-right transition-colors ${
                      isActive
                        ? 'bg-teal-50 text-teal-900 border border-teal-200'
                        : 'text-slate-700 hover:bg-slate-100 border border-transparent'
                    }`}
                  >
                    <Icon
                      className={`w-4 h-4 shrink-0 ${
                        isActive ? 'text-teal-700' : 'text-slate-400'
                      }`}
                      aria-hidden={true}
                    />
                    <span className="text-sm font-semibold">
                      {item.step}. {item.label}
                    </span>
                  </button>
                );
              })}
            </nav>
            <div className="p-4 border-t border-slate-200 space-y-2.5">
              <div className="text-xs font-semibold text-slate-800">
                {currentUser.fullName} ({isAdmin ? 'مدیر سیستم' : 'دسترسی سفارشی'})
              </div>
              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  disabled={!canBackup}
                  onClick={() => {
                    setMobileMenuOpen(false);
                    handleHeaderBackupDownload();
                  }}
                  className="inline-flex items-center justify-center gap-1 px-2 py-1.5 text-[11px] font-medium text-teal-800 bg-teal-50 hover:bg-teal-100 border border-teal-200 disabled:opacity-45 rounded"
                >
                  <Download className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>بکاپ‌گیری</span>
                </button>
                <button
                  type="button"
                  disabled={!canBackup}
                  onClick={() => {
                    setMobileMenuOpen(false);
                    backupFileInputRef.current?.click();
                  }}
                  className="inline-flex items-center justify-center gap-1 px-2 py-1.5 text-[11px] font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 disabled:opacity-45 rounded"
                >
                  <Upload className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>استفاده از بکاپ</span>
                </button>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setMobileMenuOpen(false);
                    setIsAuthModalOpen(true);
                  }}
                  className="flex-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded"
                >
                  تغییر کاربر
                </button>
                <button
                  type="button"
                  onClick={handleLogout}
                  className="px-2.5 py-1.5 text-xs font-medium text-rose-700 bg-rose-50 hover:bg-rose-100 rounded"
                >
                  خروج
                </button>
              </div>
            </div>
          </aside>
        </div>
      )}

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col">
        {/* Clean Side-by-Side 3-Zone Header */}
        <header className="sticky top-0 z-30 bg-white/95 backdrop-blur-xs border-b border-slate-200 px-3 sm:px-5 py-2 flex flex-wrap xl:flex-nowrap items-center justify-between gap-2.5 no-print">
          {/* Zone 1: Active Page Identity */}
          <div className="flex items-center gap-2.5 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="باز کردن منوی صفحات"
              className="lg:hidden p-1.5 text-slate-600 hover:bg-slate-100 rounded-md"
            >
              <Menu className="w-5 h-5" aria-hidden="true" />
            </button>
            {(() => {
              const ActiveIcon = currentNav.icon;
              const activeTone = NAV_TONES[currentNav.tone];
              return (
                <span
                  className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 shadow-2xs ${activeTone.badge}`}
                >
                  <ActiveIcon className="w-4 h-4" aria-hidden="true" />
                </span>
              );
            })()}
            <div className="min-w-0">
              <div className="text-[11px] text-slate-500 hidden sm:flex items-center gap-1 whitespace-nowrap">
                <span>شرکت مهندسی لک</span>
                <span aria-hidden="true">·</span>
                <span>صفحه {currentNav.step}</span>
              </div>
              <h1 className="text-sm sm:text-base font-bold text-slate-900 truncate whitespace-nowrap">
                {currentNav.label}
              </h1>
            </div>
          </div>

          {/* Zone 2: Side-by-Side Fiscal Period & Lock Bar */}
          <div className="inline-flex flex-wrap items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1 shrink-0">
            <label htmlFor="period-month" className="text-[11px] font-medium text-slate-600 px-1 hidden sm:inline whitespace-nowrap">
              دوره مالی:
            </label>
            <select
              id="period-month"
              aria-label="انتخاب ماه دوره مالی"
              value={appState.selectedPeriod.month}
              onChange={(e) =>
                handleSwitchPeriod({
                  ...appState.selectedPeriod,
                  month: Number(e.target.value),
                })
              }
              className="px-2 py-1 text-xs font-semibold border border-slate-200 rounded bg-white text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-600"
            >
              {JALALI_MONTHS.map((m) => {
                const optKey = formatPeriodKey({
                  year: appState.selectedPeriod.year,
                  month: m.value,
                });
                const optLocked = isPeriodLocked(appState.lockedPeriods, optKey);
                return (
                  <option key={m.value} value={m.value}>
                    {m.label}
                    {optLocked ? ' (قفل)' : ''}
                  </option>
                );
              })}
            </select>
            <select
              id="period-year"
              aria-label="انتخاب سال دوره مالی"
              value={appState.selectedPeriod.year}
              onChange={(e) =>
                handleSwitchPeriod({
                  ...appState.selectedPeriod,
                  year: Number(e.target.value),
                })
              }
              className="px-2 py-1 text-xs font-semibold border border-slate-200 rounded bg-white text-slate-800 font-mono-num tabular-nums focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-600"
            >
              {availableYears.map((y) => (
                <option key={y} value={y}>
                  {toPersianDigits(y)}
                </option>
              ))}
            </select>

            <span
              data-testid="period-lock-status"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                isCurrentPeriodLocked
                  ? 'bg-rose-50 text-rose-800 border-rose-200'
                  : 'bg-emerald-50 text-emerald-800 border-emerald-200'
              }`}
            >
              {isCurrentPeriodLocked ? (
                <>
                  <Lock className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>قفل</span>
                </>
              ) : (
                <>
                  <Unlock className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>باز</span>
                </>
              )}
            </span>

            {isAdmin &&
              (isCurrentPeriodLocked ? (
                <button
                  type="button"
                  onClick={handleUnlockCurrentPeriod}
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-amber-900 bg-amber-100 hover:bg-amber-200 border border-amber-300 rounded transition-colors whitespace-nowrap shrink-0"
                >
                  <Unlock className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>باز کردن قفل</span>
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => setIsPeriodCloseModalOpen(true)}
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded transition-colors whitespace-nowrap shrink-0"
                >
                  <Lock className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>بستن دوره / ماه بعد</span>
                </button>
              ))}
          </div>

          {/* Zone 3: Compact Actions Group */}
          <div className="inline-flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              data-testid="header-help-guide-btn"
              onClick={() => selectPage('help-guide')}
              aria-current={activePage === 'help-guide' ? 'page' : undefined}
              className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold rounded-lg border transition-colors whitespace-nowrap shrink-0 ${
                activePage === 'help-guide'
                  ? 'bg-indigo-600 text-white border-indigo-600'
                  : 'bg-indigo-50 text-indigo-800 border-indigo-200 hover:bg-indigo-100'
              }`}
            >
              <BookOpen className="w-3.5 h-3.5" aria-hidden="true" />
              <span>راهنما</span>
            </button>

            <button
              type="button"
              onClick={toggleTheme}
              aria-pressed={theme === 'dark'}
              aria-label="تغییر زمینه روز و شب"
              title={
                theme === 'dark'
                  ? 'تغییر به زمینه روشن (روز)'
                  : 'تغییر به زمینه تیره (شب)'
              }
              className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 rounded-lg transition-colors whitespace-nowrap shrink-0"
            >
              {theme === 'dark' ? (
                <>
                  <Sun className="w-3.5 h-3.5 text-amber-500" aria-hidden="true" />
                  <span className="hidden sm:inline">روز</span>
                </>
              ) : (
                <>
                  <Moon className="w-3.5 h-3.5 text-indigo-600" aria-hidden="true" />
                  <span className="hidden sm:inline">شب</span>
                </>
              )}
            </button>

            <PWAInstallButton />

            <button
              type="button"
              onClick={() => setIsAuthModalOpen(true)}
              className="hidden sm:inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold border border-slate-200 rounded-lg bg-slate-50 hover:bg-slate-100 text-slate-800 whitespace-nowrap shrink-0"
            >
              <Shield
                className={`w-3.5 h-3.5 ${isAdmin ? 'text-teal-700' : 'text-amber-600'}`}
                aria-hidden="true"
              />
              <span className="max-w-[90px] truncate">{currentUser.fullName}</span>
            </button>
          </div>
        </header>

        {/* Page Viewport */}
        <main className="flex-1 p-3 sm:p-4 lg:p-5 max-w-[1520px] w-full mx-auto space-y-3.5">
          {backupNotice && (
            <div
              role={backupNotice.type === 'error' ? 'alert' : 'status'}
              className={`rounded-lg px-4 py-2.5 text-xs flex items-center justify-between gap-2 border no-print ${
                backupNotice.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                  : 'bg-rose-50 border-rose-200 text-rose-800'
              }`}
            >
              <span>{backupNotice.message}</span>
              <button
                type="button"
                onClick={() => setBackupNotice(null)}
                aria-label="بستن پیام سیستم"
                className="p-1 hover:opacity-75"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>
          )}

          {isCurrentPeriodLocked && activePeriodLock && (
            <div
              role="status"
              data-testid="locked-period-banner"
              className="bg-rose-50 border border-rose-200 text-rose-950 rounded-lg px-4 py-3 flex flex-col md:flex-row md:items-center md:justify-between gap-3 text-xs no-print"
            >
              <div className="flex items-start md:items-center gap-2.5">
                <Lock className="w-4 h-4 text-rose-700 shrink-0 mt-0.5 md:mt-0" aria-hidden="true" />
                <div>
                  <span className="font-bold">
                    دوره مالی {formatPeriodLabel(periodKey)} قفل شده و غیرقابل ویرایش است.
                  </span>{' '}
                  <span className="text-rose-800">
                    (قفل‌شده توسط {activePeriodLock.lockedBy}
                    {activePeriodLock.lockedAt
                      ? ` در تاریخ ${activePeriodLock.lockedAt}`
                      : ''}
                    )
                  </span>
                  {!isAdmin && (
                    <span className="block md:inline md:mr-1.5 text-rose-900 font-medium">
                      — باز کردن قفل و ویرایش مجدد منحصراً بر عهده مدیر سیستم (ادمین) است.
                    </span>
                  )}
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => handleSwitchPeriod(nextPeriod)}
                  className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-teal-900 bg-white border border-teal-200 hover:bg-teal-50 rounded-md transition-colors whitespace-nowrap"
                >
                  <span>رفتن به {formatPeriodLabel(nextPeriodKey)}</span>
                  <ArrowLeft className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
                {isAdmin && (
                  <button
                    type="button"
                    onClick={handleUnlockCurrentPeriod}
                    className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 hover:bg-amber-200 border border-amber-300 rounded-md transition-colors whitespace-nowrap"
                  >
                    <Unlock className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>باز کردن قفل دوره (ادمین)</span>
                  </button>
                )}
              </div>
            </div>
          )}

          {!isAdmin && (
            <div
              role="status"
              className="bg-amber-50 border border-amber-200 text-amber-900 rounded-lg px-4 py-3 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs no-print"
            >
              <div className="flex items-center gap-2">
                <Lock className="w-4 h-4 text-amber-700 shrink-0" aria-hidden="true" />
                <span>
                  حساب کاربری <strong>{currentUser.fullName}</strong> — دسترسی‌های مجاز تعریف‌شده توسط مدیر سیستم:{' '}
                  <strong>{grantedPermissionSummary}</strong>.
                </span>
              </div>
              <button
                type="button"
                onClick={() => setIsAuthModalOpen(true)}
                className="text-amber-900 font-semibold underline hover:text-amber-950 self-start sm:self-auto whitespace-nowrap"
              >
                ورود با حساب مدیر سیستم
              </button>
            </div>
          )}

          {activePage === 'employees' && (
            <EmployeesPage
              employees={displayEmployees}
              currency={displaySettings.currency}
              periodKey={periodKey}
              isAdmin={isAdmin && !isCurrentPeriodLocked}
              canManageEmployees={canEmp && !isCurrentPeriodLocked}
              onAddEmployee={handleAddEmployee}
              onUpdateEmployee={handleUpdateEmployee}
              onToggleActive={handleToggleEmployeeActive}
              onDeleteEmployee={handleDeleteEmployee}
              onDeleteAllEmployees={handleDeleteAllEmployees}
              onImportEmployeesBatch={handleImportEmployeesBatch}
            />
          )}

          {activePage === 'payroll-data' && (
            <PayrollDataPage
              employees={displayEmployees}
              timesheets={appState.timesheets}
              loans={displayLoans}
              manualPayments={appState.manualPayments ?? []}
              settings={displaySettings}
              periodKey={periodKey}
              canEnterSalaries={canTimesheet && !isCurrentPeriodLocked}
              onUpsertTimesheet={handleUpsertTimesheet}
              onBatchUpsertTimesheets={handleBatchUpsertTimesheets}
              onFillStandardMonth={handleFillStandardMonth}
              onApplyContractUpdates={handleApplyContractUpdates}
            />
          )}

          {activePage === 'employment-decrees' && (
            <EmploymentDecreesPage
              employees={displayEmployees}
              timesheets={appState.timesheets}
              manualPayments={appState.manualPayments ?? []}
              settings={displaySettings}
              periodKey={periodKey}
              canManageEmployees={canEmp && !isCurrentPeriodLocked}
              onSaveDecree={(upd) => handleBatchSaveDecrees([upd])}
              onBatchSaveDecrees={handleBatchSaveDecrees}
              onSetDecreeRegistration={handleSetDecreeRegistration}
            />
          )}

          {activePage === 'loans-settings' && (
            <LoansSettingsPage
              employees={displayEmployees}
              loans={displayLoans}
              settings={displaySettings}
              yearlySettings={appState.yearlySettings}
              selectedYear={appState.selectedPeriod.year}
              availableYears={availableYears}
              appState={appState}
              periodKey={periodKey}
              canManageLoans={canLoan && !isCurrentPeriodLocked}
              canManageSettings={canSettings && !isCurrentPeriodLocked}
              canManageEmployees={canEmp && !isCurrentPeriodLocked}
              canManageBackup={canBackup && (!isCurrentPeriodLocked || isAdmin)}
              requestedTab={loansSettingsTab}
              requestedSettingsYear={requestedSettingsYear}
              onClearRequestedSettingsYear={() => setRequestedSettingsYear(null)}
              onApplySystemUpdate={handleApplySystemUpdate}
              onAddLoan={handleAddLoan}
              onUpdateLoan={handleUpdateLoan}
              onPayLoan={handlePayLoan}
              onUpdateLoanStatus={handleUpdateLoanStatus}
              onRecordLoanInstallment={handleRecordLoanInstallment}
              onDeleteLoan={handleDeleteLoan}
              onUpdateSettings={handleUpdateSettings}
              onSaveYearSettings={handleSaveYearSettings}
              onUpdateEmployee={handleUpdateEmployee}
              onNavigateToFinalPayments={() => selectPage('final-payments')}
              onImportState={handleImportState}
            />
          )}

          {activePage === 'manual-salary-2' && (
            <ManualSalary2Page
              employees={displayEmployees}
              manualPayments={appState.manualPayments ?? []}
              timesheets={appState.timesheets}
              currency={displaySettings.currency}
              periodKey={periodKey}
              canEnterManualSalary2={canManual2 && !isCurrentPeriodLocked}
              onUpsertManualPayments={handleUpsertManualSalary2}
              onAddManualPayments={handleAddManualSalary2Payments}
              onApplyContractUpdates={handleApplyContractUpdates}
              onUpdateManualPaymentById={handleUpdateManualSalary2PaymentById}
              onDeleteManualPaymentById={handleDeleteManualSalary2PaymentById}
            />
          )}

          {activePage === 'salary-tiers' && (
            <SalaryTiersPage
              employees={displayEmployees}
              manualPayments={appState.manualPayments ?? []}
              periodKey={periodKey}
              currency={displaySettings.currency}
              canEnterSalaryTiers={canTiers && !isCurrentPeriodLocked}
              canManageEmployees={canEmp && !isCurrentPeriodLocked}
              onUpdateEmployee={handleUpdateEmployee}
              onBatchUpdateSalaries={handleBatchUpdateSalaries}
              onImportEmployees={handleImportEmployees}
            />
          )}

          {activePage === 'final-payments' && (
            <FinalPaymentsPage
              employees={displayEmployees}
              manualPayments={appState.manualPayments ?? []}
              report={report}
              settings={displaySettings}
              appState={appState}
              periodKey={periodKey}
              selectedYear={appState.selectedPeriod.year}
              hasCustomYearSettings={Boolean(
                appState.yearlySettings?.[appState.selectedPeriod.year]
              )}
              onOpenPayrollSettings={() => {
                setLoansSettingsTab('settings');
                setActivePage('loans-settings');
              }}
              onOpenMonthlyPayslips={() => selectPage('payslips')}
            />
          )}

          {activePage === 'payslips' && (
            <MonthlyPayslipsPage
              appState={appState}
              canViewReports={canReports}
              canImportPayslips={
                (isAdmin || canEmp || canTimesheet) && !isCurrentPeriodLocked
              }
              onImportReportData={handleImportReportData}
            />
          )}

          {activePage === 'reports' && (
            <ReportsPage
              report={report}
              settings={displaySettings}
              appState={displayAppState}
              fullAppState={appState}
              isAdmin={isAdmin}
              canViewReports={canReports}
              canManageBackup={canBackup && (!isCurrentPeriodLocked || isAdmin)}
              canManageSettings={canSettings && !isCurrentPeriodLocked}
              canImportReport={(isAdmin || canEmp || canTimesheet) && !isCurrentPeriodLocked}
              onImportState={handleImportState}
              onImportReportData={handleImportReportData}
              onSaveParametricTemplate={(template) => {
                if (!isAdmin && !canSettings) return;
                setAppState((prev) => ({
                  ...prev,
                  parametricTemplates: [
                    ...(prev.parametricTemplates ?? []).filter(
                      (t) => t.id !== template.id
                    ),
                    template,
                  ],
                }));
              }}
              onDeleteParametricTemplate={(templateId) => {
                if (!isAdmin && !canSettings) return;
                setAppState((prev) => ({
                  ...prev,
                  parametricTemplates: (prev.parametricTemplates ?? []).filter(
                    (t) => t.id !== templateId
                  ),
                }));
              }}
            />
          )}

          {activePage === 'user-management' && (
            <UserManagementPage
              users={appState.users}
              currentUserId={appState.currentUserId}
              isAdmin={isAdmin}
              onAddUser={handleAddUser}
              onUpdateUser={handleUpdateUser}
              onDeleteUser={handleDeleteUser}
            />
          )}

          {activePage === 'help-guide' && (
            <HelpGuidePage
              appState={appState}
              employees={displayEmployees}
              selectedPeriod={appState.selectedPeriod}
              availableYears={availableYears}
              customGuideNotes={appState.customGuideNotes ?? []}
              canManageSystemUpdates={canManageSystemUpdates}
              onApplySystemUpdate={handleApplySystemUpdate}
              onSaveCustomGuideNote={handleSaveCustomGuideNote}
              onDeleteCustomGuideNote={handleDeleteCustomGuideNote}
              onNavigate={selectPage}
            />
          )}
        </main>
      </div>

      {isAuthModalOpen && (
        <AuthPanel
          mode="modal"
          companyName={displaySettings.companyName}
          users={appState.users}
          currentUser={currentUser}
          onLogin={handleLogin}
          onClose={() => setIsAuthModalOpen(false)}
        />
      )}

      <PeriodCloseModal
        isOpen={isPeriodCloseModalOpen && isAdmin && !isCurrentPeriodLocked}
        currentPeriodKey={periodKey}
        nextPeriodKey={nextPeriodKey}
        employeeCount={report.totals.employeeCount}
        netPayableTotal={report.totals.netPayableTotal}
        currency={displaySettings.currency}
        onClose={() => setIsPeriodCloseModalOpen(false)}
        onConfirmCloseAndRollover={() => handleCloseFiscalPeriod(true)}
        onConfirmLockOnly={() => handleCloseFiscalPeriod(false)}
      />
      <OfflineIndicator />
    </div>
  );
}
