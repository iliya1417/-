import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowLeft,
  BarChart3,
  BookOpen,
  Calendar,
  Check,
  CheckCircle2,
  ClipboardEdit,
  Download,
  Edit3,
  Eye,
  FileImage,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Lock,
  Plus,
  Printer,
  RefreshCw,
  Search,
  Settings2,
  Shield,
  Trash2,
  Upload,
  Users,
  Wallet,
  X,
} from 'lucide-react';
import type {
  AppState,
  CustomGuideItem,
  Employee,
  PageId,
  Period,
} from '../types/payroll';
import {
  JALALI_MONTHS,
  formatPeriodKey,
  formatPeriodLabel,
  toPersianDigits,
} from '../utils/payroll';
import { normalizePersianSearchText } from '../utils/employeeFilter';
import {
  deleteMonthlyPayrollScan,
  deleteScannedDocument,
  formatFileSizeFa,
  loadAllMonthlyPayrollScans,
  loadAllScannedDocuments,
  readFileAsDataUrl,
  saveMonthlyPayrollScan,
  saveScannedDocument,
  type ScannedEmployeeDocument,
  type ScannedMonthlyPayrollFile,
} from '../utils/scannedDocsStorage';
import {
  applySystemUpdateFromData,
  buildSystemUpdateJsonPackage,
  buildSystemUpdateWorkbookXlsx,
  type SystemUpdateApplyResult,
} from '../utils/settingsUpdateImport';
import { triggerXlsxDownload } from '../utils/xlsxExport';
import { CollapsibleCard } from './CollapsibleCard';

interface HelpGuidePageProps {
  appState?: AppState;
  employees: Employee[];
  selectedPeriod?: Period;
  availableYears?: number[];
  customGuideNotes: CustomGuideItem[];
  canManageSystemUpdates?: boolean;
  onApplySystemUpdate?: (
    result: SystemUpdateApplyResult
  ) => { ok: boolean; error?: string };
  onSaveCustomGuideNote: (note: CustomGuideItem) => void;
  onDeleteCustomGuideNote: (noteId: string) => void;
  onNavigate: (pageId: PageId, settingsTab?: 'loans' | 'settings') => void;
}

interface GuideStepItem {
  step: string;
  pageId: PageId;
  title: string;
  summary: string;
  icon: React.ComponentType<{ className?: string; 'aria-hidden'?: boolean }>;
  howToInput: string[];
  howToExport: string[];
}

const GUIDE_NOTE_CATEGORIES = [
  'قوانین و دستورالعمل‌ها',
  'راهنمای اکسل',
  'قراردادها و احکام',
  'بیمه و مالیات',
  'یادداشت‌های داخلی',
];

const SCANNED_DOC_CATEGORIES = [
  'کارت ملی',
  'شناسنامه',
  'دفترچه / سابقه بیمه',
  'حکم کارگزینی',
  'قرارداد کار',
  'اطلاعات بانکی',
  'مدرک تحصیلی',
  'سایر مدارک',
];

const MONTHLY_PAYROLL_SCAN_CATEGORIES = [
  'لیست امضاشده حقوق ماهانه',
  'فیش / رسید واریزی بانکی حقوق',
  'لیست بیمه تامین اجتماعی',
  'لیست مالیات حقوق و دارایی',
  'اسناد پرداخت حقوق دستی',
  'خلاصه کسورات و وام‌های ماه',
  'سایر اسناد حقوق ماهانه',
];

const GUIDE_SECTIONS: GuideStepItem[] = [
  {
    step: '۱',
    pageId: 'employees',
    title: 'مشخصات کارمندان (تعریف، ورود و خروجی اکسل)',
    summary:
      'ثبت و نگهداری اطلاعات هویتی، شماره بیمه، تماس، شماره حساب، محل خدمت، نوع قرارداد (رسمی، بازنشسته، ماده ۲۸، ماده ۳۸، شرکتی سروش) و سوابق تغییرات هر کارمند.',
    icon: Users,
    howToInput: [
      'با دکمه «ثبت کارمند جدید» اطلاعات کارمند (از جمله شماره بیمه) را دستی وارد کنید یا از «ورود کارمندان از اکسل (.xlsx)» برای بارگذاری گروهی استفاده کنید.',
      'در صورت تکراری بودن شماره کارمندی، کد ملی، شماره حساب یا نام کارمند در فایل اکسل، سیستم به‌صورت خودکار اطلاعات همان کارمند را بروزرسانی می‌کند؛ اطلاعات واردنشده نیز با خط تیره (-) نگهداری می‌شوند.',
      'در بخش «گزارش‌ساز اکسل انتخابی» می‌توانید دقیقاً بر اساس ستون‌های انتخابی خودتان (شامل ردیف و شماره بیمه) فایل اکسل را خروجی بگیرید یا به سامانه وارد کنید.',
    ],
    howToExport: [
      'در سمت راست نوار اکسل می‌توانید «گزارش‌ساز اکسل انتخابی» را باز کنید، ستون‌های دلخواه را تیک بزنید، ترتیب آن‌ها را تغییر دهید و خروجی یا ورودی بگیرید.',
      'دکمه «خروجی اکسل کارمندان (.xlsx)» تمام ستون‌های کامل پرونده پرسنل را برای ویرایش یا آرشیو تولید می‌کند.',
    ],
  },
  {
    step: '۲',
    pageId: 'employment-decrees',
    title: 'احکام استخدامی (حکم حقوقی و سنوات خدمت)',
    summary:
      'تنظیم مستقیم حکم حقوقی ماهانه، حقوق روزانه، سنوات خدمت (روزانه و ماهانه)، حق‌الزحمه روزانه و نحوه محاسبه کارکرد ویژه قراردادهای رسمی، ماده ۲۸ و شرکتی سروش.',
    icon: FileText,
    howToInput: [
      'برای هر کارمند مبلغ حکم حقوقی ماهانه، سنوات خدمت روزانه و مبنای روزانه را در جدول ردیف ۲ ثبت یا بروزرسانی کنید یا از ورودی اکسل احکام استفاده نمایید.',
      'در قراردادهای ماده ۲۸ و سروش، کارکرد روزانه از نسبت حقوق پرداختی به نرخ روزانه حکم نیز به‌صورت خودکار قابل استخراج است.',
    ],
    howToExport: [
      'تمام تغییرات حکم حقوقی و سنوات بلافاصله در صفحه ۳ (مقدار اطلاعات)، محاسبه اضافه‌کار، کسری ساعت و صفحه ۴ (پرداخت نهایی) لحاظ می‌شود.',
    ],
  },
  {
    step: '۳',
    pageId: 'payroll-data',
    title: 'مقدار اطلاعات (کارکرد دستی، اضافه‌کار و کسری ساعت)',
    summary:
      'ورود دستی کارکرد ماهانه، ساعات اضافه‌کاری، کسری ساعت، تعطیل‌کاری، شب‌کاری، غیبت، ماموریت، پاداش، مساعده و سایر کسورات هر دوره.',
    icon: ClipboardEdit,
    howToInput: [
      'ابتدا ماه و سال دوره را از نوار بالای صفحه انتخاب کنید؛ سپس تعداد روز کارکرد دستی، ساعات اضافه‌کار و کسری ساعت هر کارمند را مستقیم در جدول وارد کنید یا از ورود اکسل استفاده نمایید.',
      'برای تکمیل سریع، دکمه «پر کردن استاندارد ماه» کارکرد پیش‌فرض دوره را برای همه افراد فعال اعمال می‌کند.',
    ],
    howToExport: [
      'فایل اکسل مقدار اطلاعات دوره قابل خروجی و بارگذاری مجدد است تا تغییرات انبوه به‌راحتی در اکسل انجام شود.',
    ],
  },
  {
    step: '۴',
    pageId: 'final-payments',
    title: 'پرداخت نهایی کارمندان و حواله بانکی',
    summary:
      'محاسبه و تجمیع نهایی ناخالص، کسورات (بیمه، مالیات، قسط وام و کسری ساعت) و خالص قابل پرداخت هر کارمند بر اساس احکام وارده و کارکرد دوره با تفکیک شماره حساب و نام بانک.',
    icon: Wallet,
    howToInput: [
      'اطلاعات این صفحه به‌صورت خودکار از احکام استخدامی (ردیف ۲)، مقدار کارکرد، اضافه‌کار و کسری ساعت (ردیف ۳)، وام‌ها و پرداخت‌های دستی جمع‌بندی می‌شود.',
    ],
    howToExport: [
      'با «خروجی اکسل پرداخت نهایی» لیست کامل واریزی بانکی همراه با جمع کل دریافت کنید.',
    ],
  },
  {
    step: '۵',
    pageId: 'payslips',
    title: 'فیش حقوقی ماهانه، چاپ و ورود/خروجی اکسل',
    summary:
      'جستجوی سریع فیش ۱۲ ماهه هر کارمند یا فیش‌های یک ماه همه پرسنل، چاپ مستقیم تکی/گروهی (یا باز کردن در تب مستقل)، خروجی اکسل و ورود مجدد از اکسل.',
    icon: Printer,
    howToInput: [
      'در بالای صفحه دکمه «ورود از اکسل (.xlsx)» را بزنید؛ سیستم هم فایل فیش تکی رسمی و هم فایل جدول گروهی فیش‌ها (حتی چندماهه با ستون دوره) را خوانده و کارکرد، اضافه‌کاری، کسری ساعت، مزایا و کسورات را اعمال می‌کند.',
    ],
    howToExport: [
      'دکمه «خروجی اکسل فیش‌ها (.xlsx)» فیش‌های نمای فعلی را یکجا به اکسل می‌برد و دکمه «اکسل» کنار هر فیش، فیش رسمی چهارستونه همان کارمند را دانلود می‌کند.',
      'با زدن دکمه «چاپ» هم دیالوگ چاپ مرورگر باز می‌شود و هم پیش‌نمایش چاپی A4 با دکمه‌های «باز کردن در تب مستقل» و «دانلود فایل چاپی» نمایش داده می‌شود.',
    ],
  },
  {
    step: '۶',
    pageId: 'loans-settings',
    title: 'مدیریت کسورات، وام‌ها و تنظیمات حقوق و بیمه',
    summary:
      'ثبت وام و اقساط ماهانه پرسنل (با نمایش سه‌رقم سه‌رقم)، بارگذاری بخشنامه سالانه، تنظیم نرخ بیمه تامین اجتماعی، ضرایب اضافه‌کاری قانون کار و پلکان مالیاتی.',
    icon: Settings2,
    howToInput: [
      'در بخش «مدیریت وام کارمندان» با زدن «ثبت وام جدید»، مبلغ کل، قسط ماهانه و مانده به‌صورت خودکار سه‌رقم سه‌رقم (مانند 25,000,000) جدا می‌شود.',
      'در تب «تنظیمات حقوق، بیمه و مالیات» می‌توانید اعداد پایه و حق مسکن/بن بر اساس بخشنامه هر سال را ویرایش، بارگذاری و برای همان سال ثبت کنید.',
    ],
    howToExport: [
      'اقساط وام‌های فعال و نرخ‌های بخشنامه سال انتخابی به‌طور خودکار در محاسبات پرداخت نهایی و فیش حقوقی اعمال می‌شوند.',
    ],
  },
  {
    step: '۷',
    pageId: 'reports',
    title: 'گزارش‌دهی جامع، گزارش‌ساز پارامتریک و بکاپ',
    summary:
      'گزارش کلی لیست حقوق دوره، تحلیل هزینه‌های دپارتمان، گزارش‌ساز پارامتریک ذخیره قالب‌ها، و پشتیبان‌گیری کامل سامانه.',
    icon: BarChart3,
    howToInput: [
      'از منوی کناری سمت راست یا بخش گزارش‌دهی می‌توانید همیشه با «بکاپ‌گیری» یک فایل JSON کامل از کل اطلاعات بگیرید و در «استفاده از بکاپ» بازیابی کنید.',
    ],
    howToExport: [
      'فایل‌های خروجی گزارش جامع اکسل، CSV و ۳ ستونه حسابداری از همین صفحه قابل دریافت هستند.',
    ],
  },
  {
    step: '۸',
    pageId: 'user-management',
    title: 'مدیریت کاربری، دسترسی و بستن دوره مالی',
    summary:
      'تعریف کاربران با سطح دسترسی مجزا و قفل‌کردن دوره مالی پس از تایید نهایی حقوق ماه.',
    icon: Shield,
    howToInput: [
      'مدیر سیستم می‌تواند برای هر همکار دسترسی بخش‌های خاص (مثل ورود کارکرد یا فقط مشاهده گزارش‌ها) را تنظیم کند.',
    ],
    howToExport: [
      'با زدن «بستن و قفل دوره / ماه بعد» در نوار بالا، اسنپ‌شات همان ماه قفل شده و اطلاعات به ماه جدید منتقل می‌شود.',
    ],
  },
];

function getTodayTimestampFa(): string {
  try {
    return new Intl.DateTimeFormat('fa-IR-u-ca-persian', {
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
    }).format(new Date());
  } catch {
    return new Date().toLocaleDateString('fa-IR');
  }
}

export const HelpGuidePage: React.FC<HelpGuidePageProps> = ({
  appState,
  employees,
  selectedPeriod = { year: 1405, month: 8 },
  availableYears = [1403, 1404, 1405, 1406, 1407],
  customGuideNotes,
  canManageSystemUpdates = true,
  onApplySystemUpdate,
  onSaveCustomGuideNote,
  onDeleteCustomGuideNote,
  onNavigate,
}) => {
  const [activeTab, setActiveTab] = useState<
    'update' | 'monthly-scans' | 'employee-scans' | 'notes' | 'steps'
  >('update');
  // ── 0. System Update Package / Version / Overtime & Tax Uploader State ──
  const [updateTargetYear, setUpdateTargetYear] = useState<number>(
    selectedPeriod.year
  );
  const [isApplyingUpdate, setIsApplyingUpdate] = useState(false);
  const [updateStatus, setUpdateStatus] = useState<{
    type: 'success' | 'error';
    title: string;
    summaryItems: string[];
  } | null>(null);
  const updateFileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    setUpdateTargetYear(selectedPeriod.year);
  }, [selectedPeriod.year]);

  const handleUploadSystemUpdateFile = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    if (!canManageSystemUpdates || !appState || !onApplySystemUpdate) {
      setUpdateStatus({
        type: 'error',
        title: 'امکان به‌روزرسانی وجود ندارد',
        summaryItems: [
          'برای بارگذاری فایل به‌روزرسانی، باید دسترسی تنظیمات یا پشتیبان داشته باشید و دوره جاری قفل نباشد.',
        ],
      });
      return;
    }

    setIsApplyingUpdate(true);
    try {
      const lower = file.name.toLowerCase();
      let result: SystemUpdateApplyResult;
      if (
        lower.endsWith('.json') ||
        lower.endsWith('.csv') ||
        lower.endsWith('.tsv') ||
        lower.endsWith('.txt')
      ) {
        const text = await file.text();
        result = await applySystemUpdateFromData({
          fileName: file.name,
          text,
          currentState: appState,
          preferredYear: updateTargetYear,
        });
      } else {
        const buffer = await file.arrayBuffer();
        result = await applySystemUpdateFromData({
          fileName: file.name,
          bytes: new Uint8Array(buffer),
          currentState: appState,
          preferredYear: updateTargetYear,
        });
      }

      if (!result.ok || !result.nextState) {
        setUpdateStatus({
          type: 'error',
          title: 'خطا در خواندن یا اعمال فایل جدید',
          summaryItems: [result.error ?? 'ساختار فایل انتخاب‌شده معتبر نیست.'],
        });
        return;
      }

      const applied = onApplySystemUpdate(result);
      if (!applied.ok) {
        setUpdateStatus({
          type: 'error',
          title: 'به‌روزرسانی متوقف شد',
          summaryItems: [applied.error ?? 'اجرای تغییرات امکان‌پذیر نبود.'],
        });
        return;
      }

      if (result.targetYear) {
        setUpdateTargetYear(result.targetYear);
      }

      setUpdateStatus({
        type: 'success',
        title: `فایل «${file.name}» با موفقیت بارگذاری و اعمال شد`,
        summaryItems: result.summaryItems,
      });
    } catch {
      setUpdateStatus({
        type: 'error',
        title: 'خطا در پردازش فایل',
        summaryItems: [
          'هنگام خواندن فایل خطایی رخ داد. از سالم بودن فایل Excel (.xlsx) یا JSON اطمینان حاصل کنید.',
        ],
      });
    } finally {
      setIsApplyingUpdate(false);
    }
  };

  const handleDownloadUpdateWorkbook = () => {
    if (!appState) return;
    const bytes = buildSystemUpdateWorkbookXlsx(appState, updateTargetYear);
    triggerXlsxDownload(bytes, `lak-system-update-${updateTargetYear}.xlsx`);
  };

  const handleDownloadUpdateJsonPackage = () => {
    if (!appState) return;
    const json = buildSystemUpdateJsonPackage(
      appState,
      updateTargetYear,
      `${updateTargetYear}.1`
    );
    const blob = new Blob([json], {
      type: 'application/json;charset=utf-8;',
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `lak-update-package-${updateTargetYear}.json`;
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
  };
  // ── 1. Custom Editable Notes / Guide Articles State ──
  const [noteEditingId, setNoteEditingId] = useState<string | null>(null);
  const [noteTitle, setNoteTitle] = useState('');
  const [noteCategory, setNoteCategory] = useState(GUIDE_NOTE_CATEGORIES[0]);
  const [noteContent, setNoteContent] = useState('');
  const [noteSearch, setNoteSearch] = useState('');
  const [noteCategoryFilter, setNoteCategoryFilter] = useState<string>('all');
  const [noteNotice, setNoteNotice] = useState<string | null>(null);

  const filteredNotes = useMemo(() => {
    const q = noteSearch.trim().toLowerCase();
    return customGuideNotes.filter((item) => {
      if (noteCategoryFilter !== 'all' && item.category !== noteCategoryFilter) {
        return false;
      }
      if (!q) return true;
      return (
        item.title.toLowerCase().includes(q) ||
        item.category.toLowerCase().includes(q) ||
        item.content.toLowerCase().includes(q)
      );
    });
  }, [customGuideNotes, noteSearch, noteCategoryFilter]);

  const resetNoteForm = () => {
    setNoteEditingId(null);
    setNoteTitle('');
    setNoteCategory(GUIDE_NOTE_CATEGORIES[0]);
    setNoteContent('');
  };

  const handleSaveNoteSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanTitle = noteTitle.trim();
    const cleanContent = noteContent.trim();
    if (!cleanTitle || !cleanContent) {
      setNoteNotice('لطفاً عنوان و متن مطلب یا اطلاعات مورد نظر را وارد کنید.');
      return;
    }
    const existing = noteEditingId
      ? customGuideNotes.find((n) => n.id === noteEditingId)
      : undefined;
    const nowLabel = getTodayTimestampFa();
    onSaveCustomGuideNote({
      id: existing?.id ?? `guide-note-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      title: cleanTitle,
      category: noteCategory.trim() || GUIDE_NOTE_CATEGORIES[0],
      content: cleanContent,
      createdAt: existing?.createdAt ?? nowLabel,
      updatedAt: nowLabel,
    });
    resetNoteForm();
    setNoteNotice(
      existing
        ? 'مطلب راهنمای سفارشی با موفقیت ویرایش و ذخیره شد.'
        : 'مطلب و اطلاعات جدید با موفقیت در راهنمای سامانه ذخیره شد.'
    );
    window.setTimeout(() => setNoteNotice(null), 3200);
  };

  const startEditNote = (item: CustomGuideItem) => {
    setNoteEditingId(item.id);
    setNoteTitle(item.title);
    setNoteCategory(item.category);
    setNoteContent(item.content);
  };

  // ── 2. Per-Employee Scanned Documents Archive State ──
  const [scannedDocs, setScannedDocs] = useState<ScannedEmployeeDocument[]>([]);
  const [docsLoading, setDocsLoading] = useState(true);
  const [docEmpSearch, setDocEmpSearch] = useState('');
  const [selectedDocEmployeeId, setSelectedDocEmployeeId] = useState<string>(
    employees[0]?.id ?? ''
  );
  const [showAllEmployeesDocs, setShowAllEmployeesDocs] = useState(false);
  const [docTitle, setDocTitle] = useState('');
  const [docCategory, setDocCategory] = useState(SCANNED_DOC_CATEGORIES[0]);
  const [docNote, setDocNote] = useState('');
  const [docNotice, setDocNotice] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);
  const [isUploadingDocs, setIsUploadingDocs] = useState(false);
  const [previewDoc, setPreviewDoc] = useState<{
    title: string;
    category: string;
    subtitle: string;
    fileName: string;
    mimeType: string;
    dataUrl: string;
  } | null>(null);
  const scanFileInputRef = useRef<HTMLInputElement>(null);

  // ── 3. Monthly Payroll Scan Archive State ──
  const [monthlyScans, setMonthlyScans] = useState<ScannedMonthlyPayrollFile[]>([]);
  const [monthlyScansLoading, setMonthlyScansLoading] = useState(true);
  const [monthlyScanYear, setMonthlyScanYear] = useState<number>(selectedPeriod.year);
  const [monthlyScanMonth, setMonthlyScanMonth] = useState<number>(selectedPeriod.month);
  const [showAllMonthlyScans, setShowAllMonthlyScans] = useState<boolean>(false);
  const [monthlyScanSearch, setMonthlyScanSearch] = useState('');
  const [monthlyScanTitle, setMonthlyScanTitle] = useState('');
  const [monthlyScanCategory, setMonthlyScanCategory] = useState(
    MONTHLY_PAYROLL_SCAN_CATEGORIES[0]
  );
  const [monthlyScanNote, setMonthlyScanNote] = useState('');
  const [monthlyScanNotice, setMonthlyScanNotice] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);
  const [isUploadingMonthlyScans, setIsUploadingMonthlyScans] = useState(false);
  const monthlyScanFileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    let active = true;
    loadAllScannedDocuments()
      .then((docs) => {
        if (active) {
          setScannedDocs(docs);
          setDocsLoading(false);
        }
      })
      .catch(() => {
        if (active) setDocsLoading(false);
      });
    loadAllMonthlyPayrollScans()
      .then((scans) => {
        if (active) {
          setMonthlyScans(scans);
          setMonthlyScansLoading(false);
        }
      })
      .catch(() => {
        if (active) setMonthlyScansLoading(false);
      });
    return () => {
      active = false;
    };
  }, []);

  useEffect(() => {
    setMonthlyScanYear(selectedPeriod.year);
    setMonthlyScanMonth(selectedPeriod.month);
  }, [selectedPeriod.year, selectedPeriod.month]);

  useEffect(() => {
    if (
      employees.length > 0 &&
      !employees.some((e) => e.id === selectedDocEmployeeId)
    ) {
      setSelectedDocEmployeeId(employees[0].id);
    }
  }, [employees, selectedDocEmployeeId]);

  const docCountsByEmployee = useMemo(() => {
    const map = new Map<string, number>();
    for (const d of scannedDocs) {
      map.set(d.employeeId, (map.get(d.employeeId) ?? 0) + 1);
    }
    return map;
  }, [scannedDocs]);

  const filteredDocEmployees = useMemo(() => {
    const q = docEmpSearch.trim().toLowerCase();
    if (!q) return employees;
    return employees.filter(
      (e) =>
        e.fullName.toLowerCase().includes(q) ||
        e.personnelCode.toLowerCase().includes(q) ||
        (e.nationalId ?? '').toLowerCase().includes(q) ||
        (e.insuranceNumber ?? '').toLowerCase().includes(q)
    );
  }, [employees, docEmpSearch]);

  const selectedDocEmployee = useMemo(
    () =>
      employees.find((e) => e.id === selectedDocEmployeeId) ??
      filteredDocEmployees[0] ??
      null,
    [employees, selectedDocEmployeeId, filteredDocEmployees]
  );

  const employeesById = useMemo(() => {
    const m = new Map<string, Employee>();
    for (const e of employees) {
      m.set(e.id, e);
    }
    return m;
  }, [employees]);

  const displayedScannedDocs = useMemo(() => {
    if (showAllEmployeesDocs) return scannedDocs;
    if (!selectedDocEmployee) return [];
    return scannedDocs.filter((d) => d.employeeId === selectedDocEmployee.id);
  }, [scannedDocs, showAllEmployeesDocs, selectedDocEmployee]);

  const handleUploadScannedFiles = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    const targetEmp = selectedDocEmployee;
    if (!targetEmp) {
      e.target.value = '';
      setDocNotice({
        type: 'error',
        message: 'ابتدا یک کارمند را برای بایگانی فایل انتخاب کنید.',
      });
      return;
    }

    setIsUploadingDocs(true);
    try {
      const added: ScannedEmployeeDocument[] = [];
      const baseTime = getTodayTimestampFa();

      for (let i = 0; i < files.length; i += 1) {
        const file = files[i];
        const dataUrl = await readFileAsDataUrl(file);
        const fallbackTitle = file.name.replace(/\.[^.]+$/, '') || 'مدرک اسکن‌شده';
        const resolvedTitle =
          docTitle.trim() && files.length === 1
            ? docTitle.trim()
            : docTitle.trim()
              ? `${docTitle.trim()} (${toPersianDigits(i + 1)})`
              : fallbackTitle;

        const doc: ScannedEmployeeDocument = {
          id: `scan-${Date.now()}-${i}-${Math.random().toString(36).slice(2, 6)}`,
          employeeId: targetEmp.id,
          title: resolvedTitle,
          category: docCategory,
          note: docNote.trim(),
          fileName: file.name,
          mimeType: file.type || 'application/octet-stream',
          size: file.size,
          dataUrl,
          uploadedAt: baseTime,
        };
        await saveScannedDocument(doc);
        added.push(doc);
      }

      setScannedDocs((prev) => [...added, ...prev]);
      setDocTitle('');
      setDocNote('');
      setDocNotice({
        type: 'success',
        message: `${toPersianDigits(added.length)} فایل اسکن‌شده با موفقیت در پرونده «${
          targetEmp.fullName
        }» ذخیره شد.`,
      });
      window.setTimeout(() => setDocNotice(null), 4000);
    } catch {
      setDocNotice({
        type: 'error',
        message: 'خطا در خواندن یا ذخیره فایل اسکن‌شده. لطفاً دوباره تلاش کنید.',
      });
    } finally {
      setIsUploadingDocs(false);
      e.target.value = '';
    }
  };

  const handleDeleteScannedDoc = async (docId: string) => {
    const removed = scannedDocs.find((d) => d.id === docId);
    await deleteScannedDocument(docId);
    setScannedDocs((prev) => prev.filter((d) => d.id !== docId));
    if (removed && previewDoc?.dataUrl === removed.dataUrl) {
      setPreviewDoc(null);
    }
  };

  const monthlyYearOptions = useMemo(() => {
    const set = new Set<number>(
      availableYears && availableYears.length > 0
        ? availableYears
        : [selectedPeriod.year, selectedPeriod.year - 1, selectedPeriod.year + 1]
    );
    set.add(monthlyScanYear);
    for (const s of monthlyScans) {
      set.add(s.year);
    }
    return Array.from(set).sort((a, b) => a - b);
  }, [availableYears, selectedPeriod.year, monthlyScanYear, monthlyScans]);

  const activeMonthlyScanPeriodKey = useMemo(
    () => formatPeriodKey({ year: monthlyScanYear, month: monthlyScanMonth }),
    [monthlyScanYear, monthlyScanMonth]
  );

  const displayedMonthlyScans = useMemo(() => {
    const normQuery = normalizePersianSearchText(monthlyScanSearch);
    return monthlyScans.filter((item) => {
      if (!showAllMonthlyScans && item.periodKey !== activeMonthlyScanPeriodKey) {
        return false;
      }
      if (!normQuery) return true;
      const haystack = normalizePersianSearchText(
        [
          item.title,
          item.category,
          item.note,
          item.fileName,
          formatPeriodLabel(item.periodKey),
          item.periodKey,
        ]
          .filter(Boolean)
          .join(' ')
      );
      return normQuery
        .split(' ')
        .filter(Boolean)
        .every((tok) => haystack.includes(tok));
    });
  }, [
    monthlyScans,
    showAllMonthlyScans,
    activeMonthlyScanPeriodKey,
    monthlyScanSearch,
  ]);

  const handleUploadMonthlyScanFiles = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;

    setIsUploadingMonthlyScans(true);
    try {
      const added: ScannedMonthlyPayrollFile[] = [];
      const baseTime = getTodayTimestampFa();
      const periodKey = formatPeriodKey({
        year: monthlyScanYear,
        month: monthlyScanMonth,
      });

      for (let i = 0; i < files.length; i += 1) {
        const file = files[i];
        const dataUrl = await readFileAsDataUrl(file);
        const fallbackTitle =
          file.name.replace(/\.[^.]+$/, '') || `اسکن حقوق ${formatPeriodLabel(periodKey)}`;
        const resolvedTitle =
          monthlyScanTitle.trim() && files.length === 1
            ? monthlyScanTitle.trim()
            : monthlyScanTitle.trim()
              ? `${monthlyScanTitle.trim()} (${toPersianDigits(i + 1)})`
              : fallbackTitle;

        const scan: ScannedMonthlyPayrollFile = {
          id: `mscan-${Date.now()}-${i}-${Math.random().toString(36).slice(2, 6)}`,
          periodKey,
          year: monthlyScanYear,
          month: monthlyScanMonth,
          title: resolvedTitle,
          category: monthlyScanCategory,
          note: monthlyScanNote.trim(),
          fileName: file.name,
          mimeType: file.type || 'application/octet-stream',
          size: file.size,
          dataUrl,
          uploadedAt: baseTime,
        };
        await saveMonthlyPayrollScan(scan);
        added.push(scan);
      }

      setMonthlyScans((prev) => [...added, ...prev]);
      setMonthlyScanTitle('');
      setMonthlyScanNote('');
      setMonthlyScanNotice({
        type: 'success',
        message: `${toPersianDigits(added.length)} فایل اسکن حقوق ماهانه برای دوره «${formatPeriodLabel(
          periodKey
        )}» با موفقیت ذخیره شد.`,
      });
      window.setTimeout(() => setMonthlyScanNotice(null), 4000);
    } catch {
      setMonthlyScanNotice({
        type: 'error',
        message: 'خطا در خواندن یا ذخیره فایل اسکن حقوق ماهانه. لطفاً دوباره تلاش کنید.',
      });
    } finally {
      setIsUploadingMonthlyScans(false);
      e.target.value = '';
    }
  };

  const handleDeleteMonthlyScan = async (scanId: string) => {
    const removed = monthlyScans.find((s) => s.id === scanId);
    await deleteMonthlyPayrollScan(scanId);
    setMonthlyScans((prev) => prev.filter((s) => s.id !== scanId));
    if (removed && previewDoc?.dataUrl === removed.dataUrl) {
      setPreviewDoc(null);
    }
  };

  return (
    <div className="space-y-4">
      {/* Compact Hero + Colorful Tabs Bar */}
      <div className="bg-gradient-to-l from-teal-50/55 via-white to-indigo-50/35 border border-slate-200 rounded-xl p-3.5 sm:p-4 shadow-xs space-y-3">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div className="space-y-1">
            <div className="inline-flex items-center gap-1.5 text-teal-900 bg-teal-50 border border-teal-200 px-2.5 py-0.5 rounded-md text-[11px] font-semibold">
              <BookOpen className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
              <span>راهنما، به‌روزرسانی فایل و بایگانی اسکن‌ها</span>
            </div>
            <h2 className="text-sm sm:text-base font-bold text-slate-900">
              به‌روزرسانی سامانه، بایگانی اسکن حقوق و مدارک پرسنل و راهنمای بخش‌ها
            </h2>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 shrink-0 text-[11px]">
            <div className="bg-white/90 border border-indigo-200 rounded-lg px-3 py-1.5">
              <div className="text-indigo-700 font-medium">مطالب سفارشی</div>
              <div className="font-bold text-slate-900 font-mono-num tabular-nums">
                {toPersianDigits(customGuideNotes.length)} مورد
              </div>
            </div>
            <div className="bg-white/90 border border-emerald-200 rounded-lg px-3 py-1.5">
              <div className="text-emerald-700 font-medium">مدارک پرسنل</div>
              <div className="font-bold text-slate-900 font-mono-num tabular-nums">
                {toPersianDigits(scannedDocs.length)} فایل
              </div>
            </div>
            <div className="bg-white/90 border border-amber-200 rounded-lg px-3 py-1.5">
              <div className="text-amber-700 font-medium">اسکن حقوق ماهانه</div>
              <div className="font-bold text-slate-900 font-mono-num tabular-nums">
                {toPersianDigits(monthlyScans.length)} فایل
              </div>
            </div>
            <div className="bg-white/90 border border-sky-200 rounded-lg px-3 py-1.5">
              <div className="text-sky-700 font-medium">بخش‌های سامانه</div>
              <div className="font-bold text-sky-950">
                {toPersianDigits(GUIDE_SECTIONS.length)} گام کامل
              </div>
            </div>
          </div>
        </div>

        {/* Colorful Single-Screen Navigation Tabs */}
        <div
          role="tablist"
          aria-label="بخش‌های راهنما و بایگانی"
          className="flex flex-wrap items-center gap-1.5 pt-2 border-t border-slate-200/80"
        >
          {(
            [
              {
                id: 'update' as const,
                label: 'به‌روزرسانی فایل',
                icon: RefreshCw,
                activeCls: 'bg-teal-700 text-white border-teal-700 shadow-2xs',
                idleCls: 'bg-white text-teal-900 border-teal-200 hover:bg-teal-50',
              },
              {
                id: 'monthly-scans' as const,
                label: `اسکن حقوق ماهانه (${toPersianDigits(monthlyScans.length)})`,
                icon: Calendar,
                activeCls: 'bg-amber-700 text-white border-amber-700 shadow-2xs',
                idleCls: 'bg-white text-amber-900 border-amber-200 hover:bg-amber-50',
              },
              {
                id: 'employee-scans' as const,
                label: `اسکن مدارک پرسنل (${toPersianDigits(scannedDocs.length)})`,
                icon: FolderOpen,
                activeCls: 'bg-emerald-700 text-white border-emerald-700 shadow-2xs',
                idleCls: 'bg-white text-emerald-900 border-emerald-200 hover:bg-emerald-50',
              },
              {
                id: 'notes' as const,
                label: `مطالب سفارشی (${toPersianDigits(customGuideNotes.length)})`,
                icon: FileText,
                activeCls: 'bg-indigo-700 text-white border-indigo-700 shadow-2xs',
                idleCls: 'bg-white text-indigo-900 border-indigo-200 hover:bg-indigo-50',
              },
              {
                id: 'steps' as const,
                label: `راهنمای گام‌به‌گام (${toPersianDigits(GUIDE_SECTIONS.length)})`,
                icon: BookOpen,
                activeCls: 'bg-sky-700 text-white border-sky-700 shadow-2xs',
                idleCls: 'bg-white text-sky-900 border-sky-200 hover:bg-sky-50',
              },
            ]
          ).map((tab) => {
            const TabIcon = tab.icon;
            const selected = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                role="tab"
                aria-selected={selected}
                onClick={() => setActiveTab(tab.id)}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold border rounded-lg transition-colors whitespace-nowrap shrink-0 ${
                  selected ? tab.activeCls : tab.idleCls
                }`}
              >
                <TabIcon className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                <span>{tab.label}</span>
              </button>
            );
          })}
        </div>
      </div>

      {/* SECTION 0: System Update Uploader (New Version, Payroll Rates, Overtime & Tax) */}
      {activeTab === 'update' && (
      <CollapsibleCard
        id="guide-update-import-card"
        title="به‌روزرسانی خودکار سامانه با بارگذاری فایل جدید (نسخه جدید، حقوق و مزایا، اضافه‌کار و مالیات)"
        subtitle="فایل جدید اکسل (.xlsx) یا فایل نسخه/بسته JSON را بارگذاری کنید تا نرخ‌های حقوق، ضرایب و ساعات اضافه‌کار، جدول مالیات یا کل نسخه برنامه فوراً به‌روز شود"
        accent="teal"
        badge={
          <span className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-teal-900 bg-white border border-teal-200 rounded">
            <RefreshCw className="w-3 h-3" aria-hidden="true" />
            <span>بروزرسانی سریع</span>
          </span>
        }
        defaultOpen={true}
        resizable={false}
        bodyClassName="p-4 sm:p-5 space-y-4"
      >
        <div className="bg-slate-50 border border-slate-200 rounded-lg p-4 space-y-4">
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 items-end">
            <div className="lg:col-span-3">
              <label
                htmlFor="guide-update-year"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                سال اعمال بخشنامه / فایل
              </label>
              <select
                id="guide-update-year"
                value={updateTargetYear}
                onChange={(e) => setUpdateTargetYear(Number(e.target.value))}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white font-mono-num focus:outline-none focus:ring-2 focus:ring-teal-700/20 focus:border-teal-700"
              >
                {Array.from(
                  new Set([
                    ...availableYears,
                    selectedPeriod.year,
                    updateTargetYear,
                    1403,
                    1404,
                    1405,
                  ])
                )
                  .sort((a, b) => a - b)
                  .map((y) => (
                    <option key={y} value={y}>
                      سال {toPersianDigits(y)}
                    </option>
                  ))}
              </select>
            </div>

            <div className="lg:col-span-9 flex flex-wrap items-center gap-2.5">
              <input
                ref={updateFileInputRef}
                type="file"
                accept=".json,.xlsx,.xls,.csv,.tsv,application/json,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                onChange={(e) => void handleUploadSystemUpdateFile(e)}
                className="hidden"
                aria-label="انتخاب فایل جدید برای به‌روزرسانی سامانه"
              />
              <button
                type="button"
                disabled={!canManageSystemUpdates || isApplyingUpdate || !appState}
                onClick={() => updateFileInputRef.current?.click()}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 disabled:opacity-45 disabled:cursor-not-allowed rounded-md transition-colors shadow-2xs"
              >
                <Upload className="w-4 h-4" aria-hidden="true" />
                <span>
                  {isApplyingUpdate
                    ? 'در حال بارگذاری و اعمال...'
                    : 'بارگذاری فایل جدید و به‌روزرسانی (Excel / JSON)'}
                </span>
              </button>

              {appState && (
                <>
                  <button
                    type="button"
                    onClick={handleDownloadUpdateWorkbook}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-md transition-colors"
                  >
                    <FileSpreadsheet className="w-4 h-4" aria-hidden="true" />
                    <span>
                      دریافت فایل اکسل الگو (حقوق، اضافه‌کار و مالیات)
                    </span>
                  </button>

                  <button
                    type="button"
                    onClick={handleDownloadUpdateJsonPackage}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 rounded-md transition-colors"
                  >
                    <Download className="w-4 h-4" aria-hidden="true" />
                    <span>دریافت بسته نسخه (JSON)</span>
                  </button>
                </>
              )}
            </div>
          </div>

          {!canManageSystemUpdates && (
            <div className="px-3 py-2 text-xs rounded-md border bg-amber-50 border-amber-200 text-amber-900 flex items-center gap-2">
              <Lock className="w-4 h-4 shrink-0" aria-hidden="true" />
              <span>
                برای بارگذاری فایل به‌روزرسانی، باید دسترسی مدیریت تنظیمات یا بکاپ داشته باشید و دوره جاری قفل نباشد.
              </span>
            </div>
          )}

          {updateStatus && (
            <div
              role={updateStatus.type === 'error' ? 'alert' : 'status'}
              className={`p-3.5 rounded-lg border text-xs space-y-2 ${
                updateStatus.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-950'
                  : 'bg-rose-50 border-rose-200 text-rose-900'
              }`}
            >
              <div className="flex items-start justify-between gap-2">
                <div className="flex items-center gap-2 font-bold">
                  {updateStatus.type === 'success' ? (
                    <CheckCircle2
                      className="w-4 h-4 text-emerald-700 shrink-0"
                      aria-hidden="true"
                    />
                  ) : (
                    <AlertCircle
                      className="w-4 h-4 text-rose-700 shrink-0"
                      aria-hidden="true"
                    />
                  )}
                  <span>{updateStatus.title}</span>
                </div>
                <button
                  type="button"
                  onClick={() => setUpdateStatus(null)}
                  aria-label="بستن گزارش به‌روزرسانی"
                  className="text-slate-500 hover:text-slate-800"
                >
                  <X className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              </div>

              {updateStatus.summaryItems.length > 0 && (
                <ul className="list-disc pr-5 space-y-1 leading-5">
                  {updateStatus.summaryItems.map((line, i) => (
                    <li key={i}>{line}</li>
                  ))}
                </ul>
              )}

              {updateStatus.type === 'success' && (
                <div className="pt-1 flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => onNavigate('loans-settings', 'settings')}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-white text-emerald-900 border border-emerald-300 rounded hover:bg-emerald-100 transition-colors"
                  >
                    <Settings2 className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>بررسی نرخ‌ها، اضافه‌کار و جدول مالیات</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onNavigate('final-payments')}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-white text-teal-900 border border-teal-300 rounded hover:bg-teal-50 transition-colors"
                  >
                    <Wallet className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>مشاهده پرداخت نهایی</span>
                  </button>
                </div>
              )}
            </div>
          )}
        </div>

        <div className="grid grid-cols-1 md:grid-cols-3 gap-3 text-xs">
          <div className="bg-white border border-slate-200 rounded-lg p-3 space-y-1">
            <div className="font-bold text-teal-900">
              ۱. نسخه جدید یا فایل کامل برنامه (JSON)
            </div>
            <p className="text-slate-600 leading-5">
              بارگذاری فایل نسخه کامل یا بسته JSON به‌روزرسانی، کل تنظیمات سالانه، پرسنل و قوانین جدید را بدون نیاز به تنظیم دستی اعمال می‌کند.
            </p>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-3 space-y-1">
            <div className="font-bold text-teal-900">
              ۲. نرخ حقوق و جدول مالیات (Excel)
            </div>
            <p className="text-slate-600 leading-5">
              با ویرایش برگه‌های «تنظیمات و مزایا» و «جدول مالیات» در فایل اکسل الگو و بارگذاری مجدد آن، حق مسکن، بن، تاهل، اولاد، ضرایب و پله‌های مالیات به‌روز می‌شوند.
            </p>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-3 space-y-1">
            <div className="font-bold text-teal-900">
              ۳. اضافه‌کار کارمندان و ساعات دوره (Excel)
            </div>
            <p className="text-slate-600 leading-5">
              در برگه «اضافه‌کار کارمندان»، شمول اضافه‌کار، مبنای محاسبه، مبلغ دستی و ساعات اضافه‌کار دوره جاری هر کارمند را تغییر داده و یکجا بارگذاری کنید.
            </p>
          </div>
        </div>
      </CollapsibleCard>
      )}

      {/* SECTION A: Custom Editable Notes & Saved Information */}
      {activeTab === 'notes' && (
      <CollapsibleCard
        id="custom-guide-notes-card"
        title="بخش اول: مطالب، دستورالعمل‌ها و اطلاعات سفارشی سامانه (قابل افزودن و ذخیره)"
        subtitle="مطالب، بخشنامه‌ها، نکات کاری و اطلاعاتی که می‌خواهید در سامانه نگهداری شوند را در این بخش ثبت و ویرایش کنید"
        accent="indigo"
        badge={
          <span className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-indigo-900 bg-white border border-indigo-200 rounded">
            <FileText className="w-3 h-3" aria-hidden="true" />
            <span>{toPersianDigits(customGuideNotes.length)} مطلب</span>
          </span>
        }
        defaultOpen={true}
        resizable={false}
        bodyClassName="p-4 sm:p-5 space-y-5"
      >
        <form
          onSubmit={handleSaveNoteSubmit}
          className="bg-slate-50 border border-slate-200 rounded-lg p-4 space-y-3"
        >
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h3 className="text-xs font-bold text-indigo-950">
              {noteEditingId
                ? 'ویرایش مطلب ذخیره‌شده'
                : 'افزودن مطلب یا اطلاعات جدید به راهنما'}
            </h3>
            {noteEditingId && (
              <button
                type="button"
                onClick={resetNoteForm}
                className="text-xs text-slate-600 hover:text-slate-900 underline"
              >
                انصراف از ویرایش
              </button>
            )}
          </div>

          <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
            <div className="md:col-span-2">
              <label
                htmlFor="guide-note-title"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                عنوان مطلب / اطلاعات *
              </label>
              <input
                id="guide-note-title"
                type="text"
                value={noteTitle}
                onChange={(e) => setNoteTitle(e.target.value)}
                placeholder="مثلاً نحوه محاسبه بیمه تکمیلی یا دستورالعمل اکسل ماهانه..."
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
              />
            </div>

            <div>
              <label
                htmlFor="guide-note-category"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                دسته‌بندی / موضوع
              </label>
              <select
                id="guide-note-category"
                value={noteCategory}
                onChange={(e) => setNoteCategory(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
              >
                {GUIDE_NOTE_CATEGORIES.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div>
            <label
              htmlFor="guide-note-content"
              className="block text-xs font-medium text-slate-700 mb-1"
            >
              متن کامل مطلب و توضیحات *
            </label>
            <textarea
              id="guide-note-content"
              rows={4}
              value={noteContent}
              onChange={(e) => setNoteContent(e.target.value)}
              placeholder="متن، مراحل کار، شماره بخشنامه یا هر اطلاعاتی که می‌خواهید ذخیره بماند را اینجا بنویسید..."
              className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white leading-6 focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
            />
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2">
            {noteNotice ? (
              <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-800 bg-emerald-50 border border-emerald-200 px-3 py-1.5 rounded-md">
                <Check className="w-3.5 h-3.5" aria-hidden="true" />
                <span>{noteNotice}</span>
              </span>
            ) : (
              <span className="text-[11px] text-slate-500">
                مطالب ثبت‌شده در بکاپ JSON سامانه نیز ذخیره و بازیابی می‌شوند.
              </span>
            )}
            <button
              type="submit"
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <Plus className="w-4 h-4" aria-hidden="true" />
              <span>{noteEditingId ? 'بروزرسانی مطلب' : 'ذخیره در راهنما'}</span>
            </button>
          </div>
        </form>

        {/* Saved Notes Search & List */}
        <div className="space-y-3">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
            <div className="relative flex-1 max-w-md">
              <Search
                className="w-4 h-4 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2 pointer-events-none"
                aria-hidden="true"
              />
              <input
                type="text"
                value={noteSearch}
                onChange={(e) => setNoteSearch(e.target.value)}
                placeholder="جستجو در مطالب ذخیره‌شده..."
                className="w-full pr-9 pl-8 py-1.5 text-xs border border-slate-200 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
              />
              {noteSearch && (
                <button
                  type="button"
                  onClick={() => setNoteSearch('')}
                  aria-label="پاک کردن جستجوی مطالب"
                  className="absolute left-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                >
                  <X className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              )}
            </div>

            <div className="flex items-center gap-2">
              <label
                htmlFor="guide-note-filter-cat"
                className="text-xs text-slate-600 whitespace-nowrap"
              >
                فیلتر موضوع:
              </label>
              <select
                id="guide-note-filter-cat"
                value={noteCategoryFilter}
                onChange={(e) => setNoteCategoryFilter(e.target.value)}
                className="px-2.5 py-1.5 text-xs border border-slate-200 rounded-md bg-white"
              >
                <option value="all">همه موضوعات</option>
                {GUIDE_NOTE_CATEGORIES.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {filteredNotes.length === 0 ? (
            <div className="p-6 text-center text-xs text-slate-500 bg-slate-50 border border-dashed border-slate-300 rounded-lg">
              {customGuideNotes.length === 0
                ? 'هنوز مطلب یا یادداشت سفارشی ثبت نشده است. از فرم بالا اولین مطلب خود را اضافه و ذخیره کنید.'
                : 'مطلبی با این جستجو یا فیلتر یافت نشد.'}
            </div>
          ) : (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              {filteredNotes.map((item) => (
                <article
                  key={item.id}
                  className="bg-white border border-slate-200 rounded-lg p-4 flex flex-col justify-between gap-3 shadow-2xs"
                >
                  <div className="space-y-2">
                    <div className="flex items-start justify-between gap-2">
                      <div>
                        <span className="inline-block px-2 py-0.5 text-[10px] font-semibold bg-indigo-50 text-indigo-800 border border-indigo-200 rounded mb-1">
                          {item.category}
                        </span>
                        <h4 className="text-sm font-bold text-slate-900">
                          {item.title}
                        </h4>
                      </div>
                      <div className="flex items-center gap-1 shrink-0">
                        <button
                          type="button"
                          onClick={() => startEditNote(item)}
                          aria-label={`ویرایش ${item.title}`}
                          className="p-1.5 text-slate-600 hover:text-indigo-800 bg-slate-50 hover:bg-indigo-50 border border-slate-200 rounded transition-colors"
                        >
                          <Edit3 className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            onDeleteCustomGuideNote(item.id);
                            if (noteEditingId === item.id) resetNoteForm();
                          }}
                          aria-label={`حذف ${item.title}`}
                          className="p-1.5 text-rose-700 hover:text-rose-900 bg-rose-50 hover:bg-rose-100 border border-rose-200 rounded transition-colors"
                        >
                          <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                      </div>
                    </div>
                    <p className="text-xs text-slate-700 leading-6 whitespace-pre-line">
                      {item.content}
                    </p>
                  </div>
                  <div className="pt-2 border-t border-slate-100 text-[10px] text-slate-500 font-mono-num">
                    آخرین بروزرسانی: {item.updatedAt}
                  </div>
                </article>
              ))}
            </div>
          )}
        </div>
      </CollapsibleCard>
      )}

      {/* SECTION B: Per-Employee Scanned Documents Archive */}
      {activeTab === 'employee-scans' && (
      <CollapsibleCard
        id="scanned-documents-archive-card"
        title="بخش دوم: بایگانی فایل‌ها و مدارک اسکن‌شده بر اساس هر کارمند"
        subtitle="ذخیره‌سازی تصویر مدارک (کارت ملی، شناسنامه، بیمه، حکم، قرارداد و فایل PDF) به‌تفکیک پرونده هر کارمند"
        accent="emerald"
        badge={
          <span className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-emerald-900 bg-white border border-emerald-200 rounded">
            <FolderOpen className="w-3 h-3" aria-hidden="true" />
            <span>{toPersianDigits(scannedDocs.length)} فایل بایگانی‌شده</span>
          </span>
        }
        defaultOpen={true}
        resizable={false}
        bodyClassName="p-4 sm:p-5 space-y-5"
      >
        <div className="bg-slate-50 border border-slate-200 rounded-lg p-4 space-y-4">
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 items-end">
            <div className="lg:col-span-4">
              <label
                htmlFor="scan-emp-search"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                جستجوی کارمند (نام، کد پرسنلی یا شماره بیمه)
              </label>
              <div className="relative">
                <Search
                  className="w-4 h-4 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2 pointer-events-none"
                  aria-hidden="true"
                />
                <input
                  id="scan-emp-search"
                  type="text"
                  value={docEmpSearch}
                  onChange={(e) => setDocEmpSearch(e.target.value)}
                  placeholder="نام کارمند را بنویسید..."
                  className="w-full pr-9 pl-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-emerald-600/20 focus:border-emerald-600"
                />
              </div>
            </div>

            <div className="lg:col-span-5">
              <label
                htmlFor="scan-emp-select"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                انتخاب پرونده کارمند برای ذخیره و مشاهده مدارک *
              </label>
              <select
                id="scan-emp-select"
                value={selectedDocEmployee?.id ?? ''}
                onChange={(e) => {
                  setSelectedDocEmployeeId(e.target.value);
                  setShowAllEmployeesDocs(false);
                }}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-emerald-600/20 focus:border-emerald-600"
              >
                {filteredDocEmployees.length === 0 ? (
                  <option value="">کارمندی یافت نشد</option>
                ) : (
                  filteredDocEmployees.map((emp) => {
                    const count = docCountsByEmployee.get(emp.id) ?? 0;
                    return (
                      <option key={emp.id} value={emp.id}>
                        {emp.fullName}
                        {emp.personnelCode.trim()
                          ? ` (کد ${toPersianDigits(emp.personnelCode)})`
                          : ''}
                        {count > 0 ? ` — ${toPersianDigits(count)} مدرک` : ''}
                      </option>
                    );
                  })
                )}
              </select>
            </div>

            <div className="lg:col-span-3 flex items-center justify-end">
              <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none bg-white border border-slate-200 px-3 py-2 rounded-md">
                <input
                  type="checkbox"
                  checked={showAllEmployeesDocs}
                  onChange={(e) => setShowAllEmployeesDocs(e.target.checked)}
                  className="w-3.5 h-3.5 accent-emerald-700 rounded"
                />
                <span>نمایش بایگانی همه کارمندان</span>
              </label>
            </div>
          </div>

          {/* Upload Scanned File Inputs */}
          <div className="grid grid-cols-1 md:grid-cols-12 gap-3 pt-2 border-t border-slate-200 items-end">
            <div className="md:col-span-4">
              <label
                htmlFor="scan-doc-title"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                عنوان مدرک (اختیاری — پیش‌فرض نام فایل)
              </label>
              <input
                id="scan-doc-title"
                type="text"
                value={docTitle}
                onChange={(e) => setDocTitle(e.target.value)}
                placeholder="مثلاً اسکن روی کارت ملی یا قرارداد ۱۴۰۵"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white"
              />
            </div>

            <div className="md:col-span-3">
              <label
                htmlFor="scan-doc-category"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                نوع مدرک
              </label>
              <select
                id="scan-doc-category"
                value={docCategory}
                onChange={(e) => setDocCategory(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white"
              >
                {SCANNED_DOC_CATEGORIES.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>
            </div>

            <div className="md:col-span-3">
              <label
                htmlFor="scan-doc-note"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                توضیحات تکمیلی
              </label>
              <input
                id="scan-doc-note"
                type="text"
                value={docNote}
                onChange={(e) => setDocNote(e.target.value)}
                placeholder="توضیح کوتاه یا تاریخ اعتبار..."
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white"
              />
            </div>

            <div className="md:col-span-2">
              <input
                ref={scanFileInputRef}
                type="file"
                multiple
                accept="image/*,.pdf,application/pdf"
                onChange={handleUploadScannedFiles}
                className="hidden"
                aria-label="انتخاب فایل اسکن‌شده کارمند"
              />
              <button
                type="button"
                disabled={!selectedDocEmployee || isUploadingDocs}
                onClick={() => scanFileInputRef.current?.click()}
                className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-45 disabled:cursor-not-allowed rounded-md transition-colors whitespace-nowrap"
              >
                <Upload className="w-4 h-4" aria-hidden="true" />
                <span>{isUploadingDocs ? 'در حال ذخیره...' : 'بارگذاری اسکن'}</span>
              </button>
            </div>
          </div>

          {docNotice && (
            <div
              role={docNotice.type === 'error' ? 'alert' : 'status'}
              className={`px-3 py-2 text-xs rounded-md border flex items-center justify-between gap-2 ${
                docNotice.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                  : 'bg-rose-50 border-rose-200 text-rose-800'
              }`}
            >
              <span>{docNotice.message}</span>
              <button
                type="button"
                onClick={() => setDocNotice(null)}
                aria-label="بستن اعلان بایگانی"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>
          )}
        </div>

        {/* Scanned Documents List */}
        {docsLoading ? (
          <div className="p-6 text-center text-xs text-slate-500">
            در حال بارگذاری بایگانی مدارک...
          </div>
        ) : displayedScannedDocs.length === 0 ? (
          <div className="p-6 text-center text-xs text-slate-500 bg-slate-50 border border-dashed border-slate-300 rounded-lg">
            {selectedDocEmployee && !showAllEmployeesDocs
              ? `هنوز فایل اسکن‌شده‌ای برای «${selectedDocEmployee.fullName}» ثبت نشده است. با دکمه «بارگذاری اسکن» تصویر یا PDF مدرک را اضافه کنید.`
              : 'هنوز هیچ فایل اسکن‌شده‌ای در بایگانی ثبت نشده است.'}
          </div>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-3.5">
            {displayedScannedDocs.map((doc) => {
              const owner = employeesById.get(doc.employeeId);
              const isImage = doc.mimeType.startsWith('image/');
              return (
                <div
                  key={doc.id}
                  className="bg-white border border-slate-200 rounded-lg overflow-hidden shadow-2xs flex flex-col justify-between"
                >
                  <div>
                    <div className="h-24 bg-slate-100 border-b border-slate-200 flex items-center justify-center overflow-hidden relative">
                      {isImage ? (
                        <img
                          src={doc.dataUrl}
                          alt={doc.title}
                          className="w-full h-full object-cover"
                        />
                      ) : (
                        <div className="flex flex-col items-center gap-1.5 text-slate-500">
                          <FileText className="w-9 h-9 text-emerald-700" aria-hidden="true" />
                          <span className="text-[11px] font-medium">
                            {doc.mimeType.includes('pdf') ? 'سند PDF اسکن‌شده' : 'فایل مدرک'}
                          </span>
                        </div>
                      )}
                      <span className="absolute top-2 right-2 px-2 py-0.5 text-[10px] font-semibold bg-white/95 text-emerald-900 border border-emerald-200 rounded">
                        {doc.category}
                      </span>
                    </div>

                    <div className="p-3.5 space-y-1.5">
                      <div className="flex items-start justify-between gap-2">
                        <h4 className="text-xs font-bold text-slate-900 leading-5">
                          {doc.title}
                        </h4>
                        <span className="text-[10px] text-slate-500 font-mono-num whitespace-nowrap">
                          {formatFileSizeFa(doc.size)}
                        </span>
                      </div>
                      <div className="text-[11px] text-teal-800 font-medium">
                        کارمند: {owner?.fullName ?? 'نامشخص'}
                        {owner?.personnelCode?.trim()
                          ? ` (${toPersianDigits(owner.personnelCode)})`
                          : ''}
                      </div>
                      {doc.note && (
                        <p className="text-[11px] text-slate-600 leading-5">
                          {doc.note}
                        </p>
                      )}
                      <div className="text-[10px] text-slate-500 font-mono-num truncate">
                        {doc.fileName} · ثبت: {doc.uploadedAt}
                      </div>
                    </div>
                  </div>

                  <div className="px-3.5 py-2.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between gap-2">
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() =>
                          setPreviewDoc({
                            title: doc.title,
                            category: doc.category,
                            subtitle: `${owner?.fullName ?? 'کارمند'} · ${doc.fileName}`,
                            fileName: doc.fileName,
                            mimeType: doc.mimeType,
                            dataUrl: doc.dataUrl,
                          })
                        }
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-teal-900 bg-teal-50 hover:bg-teal-100 border border-teal-200 rounded transition-colors"
                      >
                        <Eye className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>مشاهده</span>
                      </button>
                      <a
                        href={doc.dataUrl}
                        download={doc.fileName}
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 rounded transition-colors"
                      >
                        <Download className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>دانلود</span>
                      </a>
                    </div>
                    <button
                      type="button"
                      onClick={() => void handleDeleteScannedDoc(doc.id)}
                      aria-label={`حذف مدرک ${doc.title}`}
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-rose-700 bg-rose-50 hover:bg-rose-100 border border-rose-200 rounded transition-colors"
                    >
                      <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                      <span>حذف</span>
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </CollapsibleCard>
      )}

      {/* SECTION C: Monthly Payroll Scanned Files Archive */}
      {activeTab === 'monthly-scans' && (
      <CollapsibleCard
        id="monthly-payroll-scans-card"
        title="بخش سوم: اسکن و بایگانی فایل‌های حقوق ماهانه (به تفکیک سال و ماه)"
        subtitle="ذخیره‌سازی تصویر و فایل PDF اسکن‌شده لیست حقوق امضاشده، فیش واریزی بانکی، لیست بیمه و مالیات هر ماه"
        accent="amber"
        badge={
          <span className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-amber-950 bg-white border border-amber-200 rounded">
            <Calendar className="w-3 h-3" aria-hidden="true" />
            <span>{toPersianDigits(monthlyScans.length)} فایل ماهانه</span>
          </span>
        }
        defaultOpen={true}
        resizable={false}
        bodyClassName="p-4 sm:p-5 space-y-5"
      >
        <div className="bg-slate-50 border border-slate-200 rounded-lg p-4 space-y-4">
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 items-end">
            <div className="lg:col-span-2">
              <label
                htmlFor="monthly-scan-year"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                سال مالی
              </label>
              <select
                id="monthly-scan-year"
                value={monthlyScanYear}
                onChange={(e) => {
                  setMonthlyScanYear(Number(e.target.value));
                  setShowAllMonthlyScans(false);
                }}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white font-mono-num focus:outline-none focus:ring-2 focus:ring-amber-600/20 focus:border-amber-600"
              >
                {monthlyYearOptions.map((y) => (
                  <option key={y} value={y}>
                    {toPersianDigits(y)}
                  </option>
                ))}
              </select>
            </div>

            <div className="lg:col-span-3">
              <label
                htmlFor="monthly-scan-month"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                انتخاب ماه حقوق *
              </label>
              <select
                id="monthly-scan-month"
                value={monthlyScanMonth}
                onChange={(e) => {
                  setMonthlyScanMonth(Number(e.target.value));
                  setShowAllMonthlyScans(false);
                }}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-amber-600/20 focus:border-amber-600"
              >
                {JALALI_MONTHS.map((m) => (
                  <option key={m.value} value={m.value}>
                    {m.label}
                  </option>
                ))}
              </select>
            </div>

            <div className="lg:col-span-4">
              <label
                htmlFor="monthly-scan-search"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                جستجو در اسکن‌های حقوق ماهانه
              </label>
              <div className="relative">
                <Search
                  className="w-4 h-4 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2 pointer-events-none"
                  aria-hidden="true"
                />
                <input
                  id="monthly-scan-search"
                  type="text"
                  value={monthlyScanSearch}
                  onChange={(e) => setMonthlyScanSearch(e.target.value)}
                  placeholder="عنوان، نام فایل، نوع سند یا ماه..."
                  className="w-full pr-9 pl-8 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-amber-600/20 focus:border-amber-600"
                />
                {monthlyScanSearch && (
                  <button
                    type="button"
                    onClick={() => setMonthlyScanSearch('')}
                    aria-label="پاک کردن جستجوی اسکن حقوق ماهانه"
                    className="absolute left-2 top-1/2 -translate-y-1/2 p-1 text-slate-400 hover:text-slate-700"
                  >
                    <X className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>
            </div>

            <div className="lg:col-span-3 flex items-center justify-end">
              <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none bg-white border border-slate-200 px-3 py-2 rounded-md">
                <input
                  type="checkbox"
                  checked={showAllMonthlyScans}
                  onChange={(e) => setShowAllMonthlyScans(e.target.checked)}
                  className="w-3.5 h-3.5 accent-amber-700 rounded"
                />
                <span>نمایش همه ماه‌ها و سال‌ها</span>
              </label>
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-12 gap-3 pt-2 border-t border-slate-200 items-end">
            <div className="md:col-span-4">
              <label
                htmlFor="monthly-scan-title"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                عنوان سند حقوق ماهانه (اختیاری)
              </label>
              <input
                id="monthly-scan-title"
                type="text"
                value={monthlyScanTitle}
                onChange={(e) => setMonthlyScanTitle(e.target.value)}
                placeholder={`مثلاً لیست امضاشده حقوق ${formatPeriodLabel(
                  activeMonthlyScanPeriodKey
                )}`}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white"
              />
            </div>

            <div className="md:col-span-3">
              <label
                htmlFor="monthly-scan-category"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                نوع فایل اسکن حقوق
              </label>
              <select
                id="monthly-scan-category"
                value={monthlyScanCategory}
                onChange={(e) => setMonthlyScanCategory(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white"
              >
                {MONTHLY_PAYROLL_SCAN_CATEGORIES.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>
            </div>

            <div className="md:col-span-3">
              <label
                htmlFor="monthly-scan-note"
                className="block text-xs font-medium text-slate-700 mb-1"
              >
                توضیحات / شماره سند
              </label>
              <input
                id="monthly-scan-note"
                type="text"
                value={monthlyScanNote}
                onChange={(e) => setMonthlyScanNote(e.target.value)}
                placeholder="شماره سند بانکی، تاییدیه مدیر..."
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white"
              />
            </div>

            <div className="md:col-span-2">
              <input
                ref={monthlyScanFileInputRef}
                type="file"
                multiple
                accept="image/*,.pdf,application/pdf"
                onChange={handleUploadMonthlyScanFiles}
                className="hidden"
                aria-label="انتخاب فایل اسکن‌شده حقوق ماهانه"
              />
              <button
                type="button"
                disabled={isUploadingMonthlyScans}
                onClick={() => monthlyScanFileInputRef.current?.click()}
                className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 disabled:opacity-45 disabled:cursor-not-allowed rounded-md transition-colors whitespace-nowrap"
              >
                <Upload className="w-4 h-4" aria-hidden="true" />
                <span>
                  {isUploadingMonthlyScans ? 'در حال ذخیره...' : 'بارگذاری اسکن ماه'}
                </span>
              </button>
            </div>
          </div>

          {monthlyScanNotice && (
            <div
              role={monthlyScanNotice.type === 'error' ? 'alert' : 'status'}
              className={`px-3 py-2 text-xs rounded-md border flex items-center justify-between gap-2 ${
                monthlyScanNotice.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                  : 'bg-rose-50 border-rose-200 text-rose-800'
              }`}
            >
              <span>{monthlyScanNotice.message}</span>
              <button
                type="button"
                onClick={() => setMonthlyScanNotice(null)}
                aria-label="بستن اعلان اسکن حقوق ماهانه"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>
          )}
        </div>

        {/* Monthly Payroll Scans Grid */}
        {monthlyScansLoading ? (
          <div className="p-6 text-center text-xs text-slate-500">
            در حال بارگذاری بایگانی اسکن‌های حقوق ماهانه...
          </div>
        ) : displayedMonthlyScans.length === 0 ? (
          <div className="p-6 text-center text-xs text-slate-500 bg-slate-50 border border-dashed border-slate-300 rounded-lg">
            {!showAllMonthlyScans
              ? `هنوز فایل اسکن‌شده‌ای برای حقوق ماهانه «${formatPeriodLabel(
                  activeMonthlyScanPeriodKey
                )}» ثبت نشده است. با دکمه «بارگذاری اسکن ماه» تصویر یا PDF لیست حقوق یا رسید بانکی را اضافه کنید.`
              : 'هنوز هیچ فایل اسکن‌شده حقوق ماهانه‌ای در بایگانی ثبت نشده است.'}
          </div>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-3.5">
            {displayedMonthlyScans.map((scan) => {
              const isImage = scan.mimeType.startsWith('image/');
              const periodLabel = formatPeriodLabel(scan.periodKey);
              return (
                <div
                  key={scan.id}
                  className="bg-white border border-slate-200 rounded-lg overflow-hidden shadow-2xs flex flex-col justify-between"
                >
                  <div>
                    <div className="h-24 bg-slate-100 border-b border-slate-200 flex items-center justify-center overflow-hidden relative">
                      {isImage ? (
                        <img
                          src={scan.dataUrl}
                          alt={scan.title}
                          className="w-full h-full object-cover"
                        />
                      ) : (
                        <div className="flex flex-col items-center gap-1.5 text-slate-500">
                          <FileText className="w-9 h-9 text-amber-700" aria-hidden="true" />
                          <span className="text-[11px] font-medium">
                            {scan.mimeType.includes('pdf')
                              ? 'سند PDF حقوق ماهانه'
                              : 'فایل حقوق ماهانه'}
                          </span>
                        </div>
                      )}
                      <span className="absolute top-2 right-2 px-2 py-0.5 text-[10px] font-semibold bg-white/95 text-amber-950 border border-amber-200 rounded">
                        {scan.category}
                      </span>
                      <span className="absolute top-2 left-2 px-2 py-0.5 text-[10px] font-semibold bg-amber-50/95 text-amber-900 border border-amber-300 rounded">
                        {periodLabel}
                      </span>
                    </div>

                    <div className="p-3.5 space-y-1.5">
                      <div className="flex items-start justify-between gap-2">
                        <h4 className="text-xs font-bold text-slate-900 leading-5">
                          {scan.title}
                        </h4>
                        <span className="text-[10px] text-slate-500 font-mono-num whitespace-nowrap">
                          {formatFileSizeFa(scan.size)}
                        </span>
                      </div>
                      <div className="text-[11px] text-amber-800 font-medium">
                        دوره: {periodLabel}
                      </div>
                      {scan.note && (
                        <p className="text-[11px] text-slate-600 leading-5">
                          {scan.note}
                        </p>
                      )}
                      <div className="text-[10px] text-slate-500 font-mono-num truncate">
                        {scan.fileName} · ثبت: {scan.uploadedAt}
                      </div>
                    </div>
                  </div>

                  <div className="px-3.5 py-2.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between gap-2">
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() =>
                          setPreviewDoc({
                            title: scan.title,
                            category: scan.category,
                            subtitle: `دوره ${periodLabel} · ${scan.fileName}`,
                            fileName: scan.fileName,
                            mimeType: scan.mimeType,
                            dataUrl: scan.dataUrl,
                          })
                        }
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-teal-900 bg-teal-50 hover:bg-teal-100 border border-teal-200 rounded transition-colors"
                      >
                        <Eye className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>مشاهده</span>
                      </button>
                      <a
                        href={scan.dataUrl}
                        download={scan.fileName}
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 rounded transition-colors"
                      >
                        <Download className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>دانلود</span>
                      </a>
                    </div>
                    <button
                      type="button"
                      onClick={() => void handleDeleteMonthlyScan(scan.id)}
                      aria-label={`حذف اسکن حقوق ${scan.title}`}
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-rose-700 bg-rose-50 hover:bg-rose-100 border border-rose-200 rounded transition-colors"
                    >
                      <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                      <span>حذف</span>
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </CollapsibleCard>
      )}

      {activeTab === 'steps' && (
      <div className="space-y-4">
      {/* Quick Workflow Summary */}
      <CollapsibleCard
        title="مسیر سریع اجرای حقوق ماهانه (خلاصه ۴ مرحله)"
        subtitle="پیشنهاد مسیر استاندارد از مشخصات کارمندان و احکام تا پرداخت نهایی و صدور فیش"
        accent="sky"
        defaultOpen={true}
        resizable={false}
        bodyClassName="p-3.5"
      >
        <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-4 gap-2.5 text-xs">
          <div className="bg-teal-50/60 border border-teal-200 rounded-lg p-3 space-y-1">
            <div className="font-bold text-teal-900">۱. مشخصات کارمندان</div>
            <p className="text-slate-600 leading-5">
              اطلاعات کارمندان، شماره بیمه و نوع قرارداد را ثبت یا از اکسل وارد کنید.
            </p>
          </div>
          <div className="bg-indigo-50/60 border border-indigo-200 rounded-lg p-3 space-y-1">
            <div className="font-bold text-indigo-900">۲. احکام استخدامی</div>
            <p className="text-slate-600 leading-5">
              حکم حقوقی ماهانه، نرخ روزانه و سنوات خدمت هر کارمند را ثبت و بررسی کنید.
            </p>
          </div>
          <div className="bg-sky-50/60 border border-sky-200 rounded-lg p-3 space-y-1">
            <div className="font-bold text-sky-900">۳. مقدار اطلاعات و کارکرد</div>
            <p className="text-slate-600 leading-5">
              کارکرد دستی، ساعات اضافه‌کار و کسری ساعت هر دوره را مستقیم در جدول ثبت نمایید.
            </p>
          </div>
          <div className="bg-emerald-50/60 border border-emerald-200 rounded-lg p-3 space-y-1">
            <div className="font-bold text-emerald-900">۴. پرداخت نهایی و فیش</div>
            <p className="text-slate-600 leading-5">
              پرداخت نهایی بر اساس احکام و کارکرد محاسبه می‌شود؛ سپس فیش‌ها را چاپ و بکاپ بگیرید.
            </p>
          </div>
        </div>
      </CollapsibleCard>

      {/* Module Cards */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-3.5">
        {GUIDE_SECTIONS.map((item) => {
          const Icon = item.icon;
          return (
            <section
              key={item.pageId}
              className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs flex flex-col"
            >
              <div className="px-4 sm:px-5 py-3.5 bg-slate-50/80 border-b border-slate-200 flex items-center justify-between gap-3">
                <div className="flex items-center gap-2.5 min-w-0">
                  <span className="w-8 h-8 rounded-lg bg-teal-50 border border-teal-200 text-teal-800 flex items-center justify-center shrink-0">
                    <Icon className="w-4 h-4" aria-hidden={true} />
                  </span>
                  <div className="min-w-0">
                    <h3 className="text-sm font-bold text-slate-900 truncate">
                      {item.step}. {item.title}
                    </h3>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => onNavigate(item.pageId)}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-semibold text-teal-800 bg-white hover:bg-teal-50 border border-teal-200 rounded-md transition-colors whitespace-nowrap shrink-0"
                >
                  <span>ورود به بخش</span>
                  <ArrowLeft className="w-3 h-3" aria-hidden="true" />
                </button>
              </div>

              <div className="p-4 sm:p-5 space-y-3 text-xs flex-1">
                <p className="text-slate-600 leading-5">{item.summary}</p>

                <div className="bg-slate-50/70 border border-slate-200/80 rounded-lg p-3 space-y-1.5">
                  <div className="font-bold text-slate-800 flex items-center gap-1.5">
                    <FileText className="w-3.5 h-3.5 text-teal-700" aria-hidden="true" />
                    <span>نحوه ثبت و ورود اطلاعات:</span>
                  </div>
                  <ul className="space-y-1 text-slate-600 list-disc pr-4 leading-5">
                    {item.howToInput.map((line, i) => (
                      <li key={i}>{line}</li>
                    ))}
                  </ul>
                </div>

                <div className="bg-emerald-50/40 border border-emerald-200/70 rounded-lg p-3 space-y-1.5">
                  <div className="font-bold text-emerald-900 flex items-center gap-1.5">
                    <FileSpreadsheet
                      className="w-3.5 h-3.5 text-emerald-700"
                      aria-hidden="true"
                    />
                    <span>نحوه گزارش‌گیری و خروجی:</span>
                  </div>
                  <ul className="space-y-1 text-slate-700 list-disc pr-4 leading-5">
                    {item.howToExport.map((line, i) => (
                      <li key={i}>{line}</li>
                    ))}
                  </ul>
                </div>
              </div>
            </section>
          );
        })}
      </div>
      </div>
      )}

      {/* Tip Footer */}
      <div className="bg-amber-50/70 border border-amber-200 rounded-xl p-3 flex items-start gap-2.5 text-xs text-amber-950">
        <Lock className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" aria-hidden="true" />
        <div className="leading-5">
          <strong>نکته مهم نگهداری اطلاعات:</strong> تمامی اطلاعات راهنما و فایل‌های اسکن‌شده به‌صورت آفلاین در مرورگر و دستگاه شما ذخیره می‌شوند. برای اطمینان بیشتر پیش از بستن دوره یا تغییر سیستم، از دکمه <strong>«بکاپ‌گیری»</strong> در پایین منوی کناری نسخه پشتیبان JSON تهیه کنید.
        </div>
      </div>

      {/* Document Preview Modal (Image / PDF) */}
      {previewDoc && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="scanned-doc-preview-title"
        >
          <div className="bg-white border border-slate-200 rounded-xl w-full max-w-4xl max-h-[92vh] flex flex-col shadow-xl overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3">
              <div className="flex items-center gap-2 min-w-0">
                <FileImage className="w-4 h-4 text-emerald-700 shrink-0" aria-hidden="true" />
                <div className="min-w-0">
                  <h3
                    id="scanned-doc-preview-title"
                    className="text-sm font-bold text-slate-900 truncate"
                  >
                    {previewDoc.title} ({previewDoc.category})
                  </h3>
                  <p className="text-[11px] text-slate-500 truncate">
                    {previewDoc.subtitle}
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <a
                  href={previewDoc.dataUrl}
                  download={previewDoc.fileName}
                  className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-teal-900 bg-teal-50 hover:bg-teal-100 border border-teal-200 rounded-md"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>دانلود</span>
                </a>
                <button
                  type="button"
                  onClick={() => setPreviewDoc(null)}
                  aria-label="بستن پیش‌نمایش مدرک"
                  className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
                >
                  <X className="w-5 h-5" aria-hidden="true" />
                </button>
              </div>
            </div>

            <div className="p-4 flex-1 overflow-auto bg-slate-100 flex items-center justify-center min-h-[420px]">
              {previewDoc.mimeType.startsWith('image/') ? (
                <img
                  src={previewDoc.dataUrl}
                  alt={previewDoc.title}
                  className="max-w-full max-h-[75vh] object-contain rounded border border-slate-200 bg-white"
                />
              ) : previewDoc.mimeType.includes('pdf') ? (
                <iframe
                  title={previewDoc.title}
                  src={previewDoc.dataUrl}
                  className="w-full h-[72vh] rounded border border-slate-200 bg-white"
                />
              ) : (
                <div className="text-center space-y-2 text-xs text-slate-600 p-6">
                  <FileText className="w-10 h-10 mx-auto text-slate-400" aria-hidden="true" />
                  <p>پیش‌نمایش مستقیم برای این نوع فایل در مرورگر پشتیبانی نمی‌شود. می‌توانید فایل را دانلود کنید.</p>
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
