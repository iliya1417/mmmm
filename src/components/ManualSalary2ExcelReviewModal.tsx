import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  FileSpreadsheet,
  MapPin,
  RotateCcw,
  Trash2,
  Users,
  Wallet,
  Wrench,
  X,
} from 'lucide-react';
import type { CurrencyUnit, Employee, ManualSalaryMode } from '../types/payroll';
import {
  formatMoney,
  parseNumericInput,
  resolveEmployeeNameParts,
  toEnglishDigits,
  toPersianDigits,
} from '../utils/payroll';
import {
  downloadManualSalaryNameAmountUnitXlsx,
  type ManualSalaryDefaultImportRow,
} from '../utils/xlsxExport';
import type {
  EmployeeContractUpdate,
  ManualSalary2ImportIssue,
  ManualSalary2ImportedRow,
} from '../utils/xlsxImport';

export interface ManualSalary2ReviewCommitPayload {
  finalRows: ManualSalary2ImportedRow[];
  contractUpdates: EmployeeContractUpdate[];
  repairedCount: number;
  unresolvedSkippedCount: number;
  totalAmount: number;
}

interface EditableRepairItem {
  issue: ManualSalary2ImportIssue;
  employeeId: string;
  amountText: string;
  unitType: string;
  description: string;
  mode: ManualSalaryMode;
  discarded: boolean;
}

interface EditableValidRow {
  rowKey: string;
  data: ManualSalary2ImportedRow;
  amountText: string;
  discarded: boolean;
}

interface ManualSalary2ExcelReviewModalProps {
  isOpen: boolean;
  fileName: string;
  periodLabel: string;
  periodKey: string;
  currency: CurrencyUnit;
  employees: Employee[];
  matchedRows: ManualSalary2ImportedRow[];
  issues: ManualSalary2ImportIssue[];
  employeeContractUpdates: EmployeeContractUpdate[];
  resolveUnitType: (emp: Employee) => string;
  onConfirm: (payload: ManualSalary2ReviewCommitPayload) => void;
  onCancel: () => void;
}

export const ManualSalary2ExcelReviewModal: React.FC<
  ManualSalary2ExcelReviewModalProps
> = ({
  isOpen,
  fileName,
  periodLabel,
  periodKey,
  currency,
  employees,
  matchedRows,
  issues,
  employeeContractUpdates,
  resolveUnitType,
  onConfirm,
  onCancel,
}) => {
  const employeeMap = useMemo(
    () => new Map(employees.map((e) => [e.id, e])),
    [employees]
  );

  const sortedEmployees = useMemo(() => {
    return [...employees].sort((a, b) => {
      if (a.isActive !== b.isActive) return Number(b.isActive) - Number(a.isActive);
      return a.fullName.localeCompare(b.fullName, 'fa');
    });
  }, [employees]);

  const blockingIssues = useMemo(
    () => issues.filter((it) => it.severity === 'error'),
    [issues]
  );
  const warningIssues = useMemo(
    () => issues.filter((it) => it.severity === 'warning'),
    [issues]
  );

  const [repairItems, setRepairItems] = useState<EditableRepairItem[]>(() =>
    blockingIssues.map((issue) => ({
      issue,
      employeeId: issue.matchedEmployeeId ?? '',
      amountText:
        issue.parsedAmount > 0 ? String(Math.round(issue.parsedAmount)) : '',
      unitType: issue.rawUnitType,
      description: issue.rawDescription,
      mode: issue.mode,
      discarded: false,
    }))
  );

  const [validRows, setValidRows] = useState<EditableValidRow[]>(() =>
    matchedRows.map((row, idx) => ({
      rowKey: `${row.employeeId}-${idx}`,
      data: row,
      amountText: String(Math.round(row.amount)),
      discarded: false,
    }))
  );

  const [activeTab, setActiveTab] = useState<'issues' | 'valid'>(
    issues.length > 0 ? 'issues' : 'valid'
  );
  const [empFilterText, setEmpFilterText] = useState('');
  const [modalNotice, setModalNotice] = useState<string | null>(null);

  if (!isOpen) return null;

  const filteredEmployeeOptions = (() => {
    const q = toEnglishDigits(empFilterText.trim()).toLowerCase();
    if (!q) return sortedEmployees;
    return sortedEmployees.filter(
      (e) =>
        e.fullName.toLowerCase().includes(q) ||
        toEnglishDigits(e.personnelCode).toLowerCase().includes(q) ||
        toEnglishDigits(e.nationalId).toLowerCase().includes(q) ||
        e.department.toLowerCase().includes(q)
    );
  })();

  const updateRepairItem = (
    issueId: string,
    patch: Partial<EditableRepairItem>
  ) => {
    setRepairItems((prev) =>
      prev.map((item) =>
        item.issue.id === issueId ? { ...item, ...patch } : item
      )
    );
  };

  const updateValidRow = (
    rowKey: string,
    patch: Partial<EditableValidRow> & {
      dataPatch?: Partial<ManualSalary2ImportedRow>;
    }
  ) => {
    setValidRows((prev) =>
      prev.map((row) => {
        if (row.rowKey !== rowKey) return row;
        const nextData = patch.dataPatch
          ? { ...row.data, ...patch.dataPatch }
          : row.data;
        return {
          ...row,
          ...patch,
          data: nextData,
        };
      })
    );
  };

  const getRepairResolvedAmount = (item: EditableRepairItem): number =>
    Math.max(0, Math.round(parseNumericInput(toEnglishDigits(item.amountText))));

  const isRepairResolved = (item: EditableRepairItem): boolean =>
    !item.discarded && Boolean(item.employeeId) && getRepairResolvedAmount(item) > 0;

  const repairedCount = repairItems.filter(isRepairResolved).length;
  const unresolvedErrorCount = repairItems.filter(
    (it) => !it.discarded && !isRepairResolved(it)
  ).length;
  const discardedErrorCount = repairItems.filter((it) => it.discarded).length;

  const warningCount = warningIssues.length;

  const buildCombinedFinalRows = (): ManualSalary2ImportedRow[] => {
    const byEmp = new Map<string, ManualSalary2ImportedRow>();

    for (const vr of validRows) {
      if (vr.discarded) continue;
      const amt = Math.max(
        0,
        Math.round(parseNumericInput(toEnglishDigits(vr.amountText)))
      );
      if (amt <= 0) continue;
      const emp = employeeMap.get(vr.data.employeeId);
      if (!emp) continue;
      byEmp.set(vr.data.employeeId, {
        ...vr.data,
        amount: amt,
        splitPayments:
          vr.data.splitPayments && vr.data.splitPayments.length > 0 && amt === Math.round(vr.data.amount)
            ? vr.data.splitPayments
            : undefined,
      });
    }

    for (const item of repairItems) {
      if (!isRepairResolved(item)) continue;
      const amt = getRepairResolvedAmount(item);
      const emp = employeeMap.get(item.employeeId);
      if (!emp || amt <= 0) continue;
      const unitLabel = item.unitType.trim() || resolveUnitType(emp);
      const prev = byEmp.get(emp.id);
      if (prev) {
        const prevParts = prev.splitPayments ?? [
          {
            amount: prev.amount,
            mode: prev.mode,
            unitType: prev.unitType,
            description: prev.description,
            hazardPay: prev.hazardPay,
            nonCalloutPay: prev.nonCalloutPay,
            terminationDate: prev.terminationDate,
            secondSalaryBonus: prev.secondSalaryBonus,
            deduction1: prev.deduction1,
            commuteAllowance: prev.commuteAllowance,
          },
        ];
        byEmp.set(emp.id, {
          ...prev,
          amount: prev.amount + amt,
          mode: item.mode,
          unitType: unitLabel || prev.unitType,
          description:
            prev.description && item.description && prev.description !== item.description
              ? `${prev.description} / ${item.description}`
              : item.description || prev.description,
          splitPayments: [
            ...prevParts,
            {
              amount: amt,
              mode: item.mode,
              unitType: unitLabel || undefined,
              description: item.description,
              hazardPay: item.issue.hazardPay,
              nonCalloutPay: item.issue.nonCalloutPay,
              terminationDate: item.issue.terminationDate,
              secondSalaryBonus: item.issue.secondSalaryBonus,
              deduction1: item.issue.deduction1,
              commuteAllowance: item.issue.commuteAllowance,
            },
          ],
        });
      } else {
        byEmp.set(emp.id, {
          employeeId: emp.id,
          amount: amt,
          mode: item.mode,
          unitType: unitLabel || undefined,
          description: item.description,
          hazardPay: item.issue.hazardPay,
          nonCalloutPay: item.issue.nonCalloutPay,
          terminationDate: item.issue.terminationDate,
          secondSalaryBonus: item.issue.secondSalaryBonus,
          deduction1: item.issue.deduction1,
          commuteAllowance: item.issue.commuteAllowance,
        });
      }
    }

    return Array.from(byEmp.values());
  };

  const combinedRows = buildCombinedFinalRows();
  const combinedTotalAmount = combinedRows.reduce(
    (s, r) => s + Math.max(0, Math.round(r.amount)),
    0
  );
  const combinedRowCount = combinedRows.reduce(
    (s, r) => s + (r.splitPayments?.length ?? 1),
    0
  );

  const handleDownloadFixedExcel = () => {
    if (combinedRows.length === 0) return;
    const exportRows: ManualSalaryDefaultImportRow[] = [];
    for (const row of combinedRows) {
      const emp = employeeMap.get(row.employeeId);
      if (!emp) continue;
      const parts = resolveEmployeeNameParts(emp);
      if (row.splitPayments && row.splitPayments.length > 0) {
        for (const sp of row.splitPayments) {
          exportRows.push({
            firstName: parts.firstName,
            lastName: parts.lastName,
            fullName: emp.fullName,
            amount: Math.max(0, Math.round(sp.amount)),
            unitType: sp.unitType || row.unitType || resolveUnitType(emp),
          });
        }
      } else {
        exportRows.push({
          firstName: parts.firstName,
          lastName: parts.lastName,
          fullName: emp.fullName,
          amount: Math.max(0, Math.round(row.amount)),
          unitType: row.unitType || resolveUnitType(emp),
        });
      }
    }
    const cleanBase = fileName.replace(/\.(xlsx|xls|csv|tsv|txt)$/i, '');
    downloadManualSalaryNameAmountUnitXlsx(
      exportRows,
      `${cleanBase}-repaired-${periodKey}.xlsx`
    );
    setModalNotice(
      `فایل اکسل اصلاح‌شده دانلود شد (${toPersianDigits(
        exportRows.length
      )} ردیف · جمع مبلغ: ${formatMoney(combinedTotalAmount)} ${currency}).`
    );
  };

  const handleConfirmClick = () => {
    const extraContracts: EmployeeContractUpdate[] = [...employeeContractUpdates];
    for (const item of repairItems) {
      if (isRepairResolved(item) && item.issue.contractUpdate) {
        extraContracts.push({
          ...item.issue.contractUpdate,
          employeeId: item.employeeId,
        });
      }
    }
    onConfirm({
      finalRows: combinedRows,
      contractUpdates: extraContracts,
      repairedCount,
      unresolvedSkippedCount: unresolvedErrorCount + discardedErrorCount,
      totalAmount: combinedTotalAmount,
    });
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-3 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="ms2-excel-review-title"
    >
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-5xl max-h-[92vh] flex flex-col shadow-2xl overflow-hidden">
        {/* Header */}
        <div className="px-5 py-3.5 bg-teal-50 border-b border-teal-200 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <FileSpreadsheet
              className="w-5 h-5 text-teal-700 shrink-0"
              aria-hidden="true"
            />
            <div className="min-w-0">
              <h3
                id="ms2-excel-review-title"
                className="text-sm font-bold text-teal-950 truncate"
              >
                بررسی مغایرت‌ها و اصلاح مستقیم فایل اکسل قبل از ثبت — {periodLabel}
              </h3>
              <p className="text-[11px] text-teal-800 truncate" dir="ltr">
                {fileName}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onCancel}
            aria-label="بستن پنجره بررسی و اصلاح اکسل"
            className="p-1.5 text-teal-700 hover:text-teal-950 rounded-md transition-colors"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        {/* Summary Strip */}
        <div className="px-5 pt-4 pb-3 border-b border-slate-200 bg-slate-50/70 space-y-3">
          {/* Pre-Import Confirmation Question Banner */}
          <div
            role="status"
            className={`rounded-lg border px-3.5 py-2.5 text-xs leading-5 flex items-start gap-2.5 ${
              unresolvedErrorCount > 0 || warningCount > 0
                ? 'bg-amber-50 border-amber-300 text-amber-950'
                : 'bg-emerald-50 border-emerald-200 text-emerald-950'
            }`}
          >
            {unresolvedErrorCount > 0 || warningCount > 0 ? (
              <AlertTriangle
                className="w-4 h-4 text-amber-700 shrink-0 mt-0.5"
                aria-hidden="true"
              />
            ) : (
              <CheckCircle2
                className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5"
                aria-hidden="true"
              />
            )}
            <div className="space-y-0.5">
              <div className="font-bold">
                {unresolvedErrorCount > 0 || warningCount > 0
                  ? 'بررسی پیش از ورود اعداد به جدول: آیا اطلاعات و اشکالات فایل اکسل مورد تایید است؟'
                  : 'بررسی فایل اکسل انجام شد و اشکالی یافت نشد — آیا مبالغ زیر وارد جدول پرداخت حقوق شود؟'}
              </div>
              <p className="text-[11px] opacity-90">
                {unresolvedErrorCount > 0 || warningCount > 0
                  ? `پیش از ورود مبالغ به سیستم، ${toPersianDigits(
                      unresolvedErrorCount
                    )} خطای نیازمند اصلاح و ${toPersianDigits(
                      warningCount
                    )} هشدار/مغایرت شناسایی شده در پایین نمایش داده شده است. پس از بررسی یا اصلاح، دکمه «تایید و ورود اطلاعات» را بزنید.`
                  : `تعداد ${toPersianDigits(
                      combinedRows.length
                    )} کارمند با جمع کل ${formatMoney(
                      combinedTotalAmount
                    )} ${currency} آماده ورود است. در صورت صحت ارقام، دکمه «تایید و ورود اطلاعات» را بزنید.`}
              </p>
            </div>
          </div>

          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
            <div className="bg-white border border-slate-200 rounded-lg px-3.5 py-2.5">
              <div className="flex items-center gap-1.5 text-[11px] text-slate-500">
                <Users className="w-3.5 h-3.5 text-teal-700" aria-hidden="true" />
                <span>تعداد نفرات آماده ثبت</span>
              </div>
              <div className="mt-1 text-base font-bold text-slate-900 font-mono-num tabular-nums">
                {toPersianDigits(combinedRows.length)} نفر
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-lg px-3.5 py-2.5">
              <div className="flex items-center gap-1.5 text-[11px] text-slate-500">
                <FileSpreadsheet
                  className="w-3.5 h-3.5 text-indigo-700"
                  aria-hidden="true"
                />
                <span>تعداد ردیف‌ها</span>
              </div>
              <div className="mt-1 text-base font-bold text-slate-900 font-mono-num tabular-nums">
                {toPersianDigits(combinedRowCount)} ردیف
              </div>
            </div>

            <div className="bg-emerald-50/80 border border-emerald-200 rounded-lg px-3.5 py-2.5">
              <div className="flex items-center gap-1.5 text-[11px] text-emerald-800">
                <Wallet className="w-3.5 h-3.5 text-emerald-700" aria-hidden="true" />
                <span>جمع مبلغ کل قابل ثبت</span>
              </div>
              <div className="mt-1 text-base font-bold text-emerald-950 font-mono-num tabular-nums">
                {formatMoney(combinedTotalAmount)}{' '}
                <span className="text-[11px] font-medium text-emerald-800">
                  {currency}
                </span>
              </div>
            </div>

            <div
              className={`border rounded-lg px-3.5 py-2.5 ${
                unresolvedErrorCount > 0
                  ? 'bg-rose-50 border-rose-200'
                  : warningCount > 0
                    ? 'bg-amber-50 border-amber-200'
                    : 'bg-emerald-50/70 border-emerald-200'
              }`}
            >
              <div className="flex items-center gap-1.5 text-[11px] text-slate-600">
                <AlertTriangle
                  className={`w-3.5 h-3.5 ${
                    unresolvedErrorCount > 0
                      ? 'text-rose-700'
                      : warningCount > 0
                        ? 'text-amber-700'
                        : 'text-emerald-700'
                  }`}
                  aria-hidden="true"
                />
                <span>وضعیت مغایرت‌ها</span>
              </div>
              <div className="mt-1 text-xs font-bold text-slate-900 font-mono-num">
                {unresolvedErrorCount > 0 ? (
                  <span className="text-rose-800">
                    {toPersianDigits(unresolvedErrorCount)} خطای نیازمند اصلاح
                  </span>
                ) : repairedCount > 0 ? (
                  <span className="text-emerald-800">
                    {toPersianDigits(repairedCount)} ردیف اصلاح شد
                  </span>
                ) : warningCount > 0 ? (
                  <span className="text-amber-800">
                    {toPersianDigits(warningCount)} مغایرت / هشدار مبلغ
                  </span>
                ) : (
                  <span className="text-emerald-800">بدون مغایرت</span>
                )}
              </div>
            </div>
          </div>

          {/* Navigation Tabs */}
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setActiveTab('issues')}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                  activeTab === 'issues'
                    ? 'bg-white text-slate-900 border-teal-500 shadow-xs'
                    : 'bg-slate-100 text-slate-600 border-slate-200 hover:bg-white'
                }`}
              >
                <Wrench className="w-3.5 h-3.5 text-amber-700" aria-hidden="true" />
                <span>
                  مغایرت‌ها و اصلاح درجا ({toPersianDigits(issues.length)})
                </span>
              </button>
              <button
                type="button"
                onClick={() => setActiveTab('valid')}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                  activeTab === 'valid'
                    ? 'bg-white text-slate-900 border-teal-500 shadow-xs'
                    : 'bg-slate-100 text-slate-600 border-slate-200 hover:bg-white'
                }`}
              >
                <CheckCircle2
                  className="w-3.5 h-3.5 text-emerald-700"
                  aria-hidden="true"
                />
                <span>
                  ردیف‌های معتبر و آماده ثبت ({toPersianDigits(combinedRows.length)})
                </span>
              </button>
            </div>

            {repairItems.length > 0 && (
              <div className="flex items-center gap-2">
                <input
                  type="text"
                  value={empFilterText}
                  onChange={(e) => setEmpFilterText(e.target.value)}
                  placeholder="فیلتر لیست پرسنل (نام یا کد)..."
                  aria-label="فیلتر لیست کارمندان برای اصلاح مغایرت"
                  className="px-2.5 py-1 text-xs border border-slate-200 rounded-md bg-white text-slate-800 w-52 focus:outline-none focus:border-teal-600"
                />
              </div>
            )}
          </div>
        </div>

        {/* Scrollable Content */}
        <div className="p-5 overflow-y-auto space-y-4 text-xs flex-1">
          {modalNotice && (
            <div
              role="status"
              className="px-3.5 py-2 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-900 flex items-center justify-between gap-2"
            >
              <span>{modalNotice}</span>
              <button
                type="button"
                onClick={() => setModalNotice(null)}
                aria-label="بستن پیام"
                className="p-0.5 hover:opacity-75"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>
          )}

          {activeTab === 'issues' && (
            <div className="space-y-4">
              {issues.length === 0 ? (
                <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 px-4 py-6 text-center text-emerald-900 space-y-1">
                  <CheckCircle2
                    className="w-7 h-7 text-emerald-700 mx-auto"
                    aria-hidden="true"
                  />
                  <p className="font-semibold text-sm">
                    همه ردیف‌های فایل اکسل بدون مغایرت با فهرست پرسنل تطبیق داده شدند.
                  </p>
                  <p className="text-[11px] text-emerald-800">
                    در صورت نیاز می‌توانید در تب «ردیف‌های معتبر و آماده ثبت» مقادیر را بررسی یا ویرایش کنید و سپس تایید بزنید.
                  </p>
                </div>
              ) : (
                <>
                  {/* Blocking / Unmatched / Zero-Amount Rows (Editable In-Place) */}
                  {repairItems.length > 0 && (
                    <div className="space-y-3">
                      <div className="flex items-center justify-between gap-2">
                        <h4 className="font-bold text-rose-900 flex items-center gap-1.5">
                          <AlertTriangle className="w-4 h-4 text-rose-700" aria-hidden="true" />
                          <span>
                            خطاها و ردیف‌های نیازمند اصلاح در اکسل ({toPersianDigits(repairItems.length)} مورد)
                          </span>
                        </h4>
                        <span className="text-[11px] text-slate-500">
                          کارمند یا مبلغ را در همین کادر اصلاح کنید تا مستقیم در جدول ثبت شود
                        </span>
                      </div>

                      {repairItems.map((item) => {
                        const resolved = isRepairResolved(item);
                        const selectedEmp = item.employeeId
                          ? employeeMap.get(item.employeeId)
                          : undefined;

                        return (
                          <div
                            key={item.issue.id}
                            data-testid={`repair-issue-${item.issue.excelRowNumber}`}
                            className={`rounded-xl border p-3.5 space-y-3 transition-colors ${
                              item.discarded
                                ? 'bg-slate-50 border-slate-200 opacity-65'
                                : resolved
                                  ? 'bg-emerald-50/60 border-emerald-300'
                                  : 'bg-rose-50/50 border-rose-300'
                            }`}
                          >
                            {/* Error Reason & Exact Excel Location */}
                            <div className="flex flex-wrap items-start justify-between gap-2">
                              <div className="space-y-1">
                                <div className="flex flex-wrap items-center gap-1.5">
                                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-slate-800 text-white text-[11px] font-mono-num">
                                    <MapPin className="w-3 h-3" aria-hidden="true" />
                                    {item.issue.location}
                                  </span>
                                  {resolved ? (
                                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-700 text-white text-[11px] font-semibold">
                                      <Check className="w-3 h-3" aria-hidden="true" />
                                      اصلاح شد (آماده ثبت)
                                    </span>
                                  ) : item.discarded ? (
                                    <span className="px-2 py-0.5 rounded bg-slate-500 text-white text-[11px]">
                                      حذف‌شده از ورود
                                    </span>
                                  ) : (
                                    <span className="px-2 py-0.5 rounded bg-rose-700 text-white text-[11px] font-semibold">
                                      نیازمند اصلاح
                                    </span>
                                  )}
                                </div>
                                <p className="text-xs font-semibold text-slate-900">
                                  علت مغایرت: {item.issue.reason}
                                </p>
                                <p className="text-[11px] text-slate-600">
                                  مقدار خام در فایل — نام/کد:{' '}
                                  <strong className="text-slate-800">
                                    {item.issue.rawName || item.issue.rawCode || 'خالی'}
                                  </strong>{' '}
                                  · مبلغ خام:{' '}
                                  <strong className="text-slate-800 font-mono-num">
                                    {item.issue.rawAmountText || 'خالی'}
                                  </strong>
                                  {item.issue.rawUnitType
                                    ? ` · محل خدمت: ${item.issue.rawUnitType}`
                                    : ''}
                                </p>
                              </div>

                              <button
                                type="button"
                                onClick={() =>
                                  updateRepairItem(item.issue.id, {
                                    discarded: !item.discarded,
                                  })
                                }
                                className={`inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium rounded-md border transition-colors ${
                                  item.discarded
                                    ? 'bg-white text-teal-800 border-teal-300 hover:bg-teal-50'
                                    : 'bg-white text-rose-700 border-rose-200 hover:bg-rose-50'
                                }`}
                              >
                                {item.discarded ? (
                                  <>
                                    <RotateCcw className="w-3 h-3" aria-hidden="true" />
                                    <span>بازگردانی ردیف</span>
                                  </>
                                ) : (
                                  <>
                                    <Trash2 className="w-3 h-3" aria-hidden="true" />
                                    <span>حذف این ردیف</span>
                                  </>
                                )}
                              </button>
                            </div>

                            {/* Close-Name Quick-Pick Controls (when names are close/ambiguous) */}
                            {!item.discarded &&
                              item.issue.suggestedCandidates &&
                              item.issue.suggestedCandidates.length > 0 && (
                                <div className="bg-amber-50/90 border border-amber-200 rounded-lg px-3 py-2 space-y-1.5">
                                  <div className="text-[11px] font-semibold text-amber-950">
                                    اسامی نزدیک یافت‌شده (انتخاب سریع با یک کلیک):
                                  </div>
                                  <div className="flex flex-wrap gap-1.5">
                                    {item.issue.suggestedCandidates.map((cand) => {
                                      const isChosen = item.employeeId === cand.employeeId;
                                      const candEmp = employeeMap.get(cand.employeeId);
                                      return (
                                        <button
                                          key={cand.employeeId}
                                          type="button"
                                          onClick={() =>
                                            updateRepairItem(item.issue.id, {
                                              employeeId: cand.employeeId,
                                              unitType:
                                                item.unitType ||
                                                (candEmp ? resolveUnitType(candEmp) : ''),
                                            })
                                          }
                                          className={`inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] rounded-md border transition-colors ${
                                            isChosen
                                              ? 'bg-teal-700 text-white border-teal-700 font-semibold'
                                              : 'bg-white text-slate-800 border-amber-300 hover:bg-amber-100'
                                          }`}
                                        >
                                          <span>{cand.fullName}</span>
                                          {cand.personnelCode && (
                                            <span className="opacity-75 font-mono-num">
                                              ({toPersianDigits(cand.personnelCode)})
                                            </span>
                                          )}
                                          <span
                                            className={`px-1.5 py-0.2 rounded text-[10px] font-mono-num ${
                                              isChosen
                                                ? 'bg-teal-900/60 text-white'
                                                : 'bg-amber-100 text-amber-900'
                                            }`}
                                          >
                                            شباهت {toPersianDigits(cand.score)}٪
                                          </span>
                                        </button>
                                      );
                                    })}
                                  </div>
                                </div>
                              )}

                            {/* Inline Edit Controls */}
                            {!item.discarded && (
                              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 bg-white border border-slate-200 rounded-lg p-3">
                                <label className="block space-y-1">
                                  <span className="text-[11px] font-semibold text-slate-700">
                                    انتخاب / اصلاح کارمند *
                                  </span>
                                  <select
                                    aria-label={`انتخاب کارمند برای ردیف ${item.issue.excelRowNumber}`}
                                    value={item.employeeId}
                                    onChange={(e) => {
                                      const emp = employeeMap.get(e.target.value);
                                      updateRepairItem(item.issue.id, {
                                        employeeId: e.target.value,
                                        unitType:
                                          item.unitType ||
                                          (emp ? resolveUnitType(emp) : ''),
                                      });
                                    }}
                                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-900 focus:outline-none focus:border-teal-600"
                                  >
                                    <option value="">-- انتخاب کارمند از سامانه --</option>
                                    {filteredEmployeeOptions.map((emp) => (
                                      <option key={emp.id} value={emp.id}>
                                        {emp.fullName}
                                        {emp.personnelCode
                                          ? ` (کد ${emp.personnelCode})`
                                          : ''}
                                        {!emp.isActive ? ' [غیرفعال]' : ''}
                                      </option>
                                    ))}
                                    {selectedEmp &&
                                      !filteredEmployeeOptions.some(
                                        (e) => e.id === selectedEmp.id
                                      ) && (
                                        <option value={selectedEmp.id}>
                                          {selectedEmp.fullName}
                                        </option>
                                      )}
                                  </select>
                                </label>

                                <label className="block space-y-1">
                                  <span className="text-[11px] font-semibold text-slate-700">
                                    مبلغ اصلاح‌شده ({currency}) *
                                  </span>
                                  <input
                                    type="text"
                                    inputMode="numeric"
                                    dir="ltr"
                                    aria-label={`مبلغ اصلاح‌شده برای ردیف ${item.issue.excelRowNumber}`}
                                    value={item.amountText}
                                    onChange={(e) =>
                                      updateRepairItem(item.issue.id, {
                                        amountText: e.target.value,
                                      })
                                    }
                                    placeholder="مثلاً 18000000"
                                    className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md bg-white text-slate-900 text-left focus:outline-none focus:border-teal-600"
                                  />
                                </label>

                                <label className="block space-y-1">
                                  <span className="text-[11px] font-semibold text-slate-700">
                                    محل خدمت / ردیف
                                  </span>
                                  <input
                                    type="text"
                                    aria-label={`محل خدمت برای ردیف ${item.issue.excelRowNumber}`}
                                    value={item.unitType}
                                    onChange={(e) =>
                                      updateRepairItem(item.issue.id, {
                                        unitType: e.target.value,
                                      })
                                    }
                                    placeholder={
                                      selectedEmp
                                        ? resolveUnitType(selectedEmp)
                                        : 'مثلاً تولید صدا'
                                    }
                                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-900 focus:outline-none focus:border-teal-600"
                                  />
                                </label>

                                <label className="block space-y-1">
                                  <span className="text-[11px] font-semibold text-slate-700">
                                    نوع پرداخت و شرح
                                  </span>
                                  <div className="flex gap-1.5">
                                    <select
                                      aria-label={`نوع پرداخت برای ردیف ${item.issue.excelRowNumber}`}
                                      value={item.mode}
                                      onChange={(e) =>
                                        updateRepairItem(item.issue.id, {
                                          mode: e.target.value as ManualSalaryMode,
                                        })
                                      }
                                      className="px-2 py-1.5 text-[11px] border border-slate-300 rounded-md bg-white text-slate-900 focus:outline-none focus:border-teal-600"
                                    >
                                      <option value="override">جایگزین</option>
                                      <option value="additional">اضافه</option>
                                    </select>
                                    <input
                                      type="text"
                                      value={item.description}
                                      onChange={(e) =>
                                        updateRepairItem(item.issue.id, {
                                          description: e.target.value,
                                        })
                                      }
                                      placeholder="توضیح"
                                      className="min-w-0 flex-1 px-2 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-900 focus:outline-none focus:border-teal-600"
                                    />
                                  </div>
                                </label>
                              </div>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  )}

                  {/* Warning / Comparison Discrepancies (e.g. Amount Diff With Existing Period, Inactive, Duplicate) */}
                  {warningIssues.length > 0 && (
                    <div className="space-y-2.5">
                      <h4 className="font-bold text-amber-900 flex items-center gap-1.5">
                        <AlertTriangle className="w-4 h-4 text-amber-700" aria-hidden="true" />
                        <span>
                          مغایرت‌های تطبیقی با حقوق فعلی دوره و هشدارها ({toPersianDigits(warningIssues.length)} مورد)
                        </span>
                      </h4>
                      {warningIssues.map((warn) => {
                        const targetValid = validRows.find(
                          (vr) => vr.data.employeeId === warn.matchedEmployeeId && !vr.discarded
                        );
                        return (
                          <div
                            key={warn.id}
                            className="rounded-xl border border-amber-200 bg-amber-50/70 p-3 space-y-2"
                          >
                            <div className="flex flex-wrap items-center justify-between gap-2">
                              <div className="space-y-1">
                                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-amber-900/85 text-white text-[11px] font-mono-num">
                                  <MapPin className="w-3 h-3" aria-hidden="true" />
                                  {warn.location}
                                </span>
                                <p className="text-xs font-semibold text-amber-950">
                                  {warn.reason}
                                </p>
                              </div>

                              {targetValid && (
                                <div className="flex flex-wrap items-center gap-2">
                                  {typeof warn.existingSavedAmount === 'number' &&
                                    warn.existingSavedAmount > 0 && (
                                      <button
                                        type="button"
                                        onClick={() =>
                                          updateValidRow(targetValid.rowKey, {
                                            amountText: String(
                                              Math.round(warn.existingSavedAmount!)
                                            ),
                                          })
                                        }
                                        className="px-2.5 py-1 text-[11px] font-medium bg-white border border-amber-300 text-amber-900 hover:bg-amber-100 rounded-md transition-colors"
                                      >
                                        استفاده از مبلغ فعلی ({formatMoney(warn.existingSavedAmount)})
                                      </button>
                                    )}
                                  <input
                                    type="text"
                                    inputMode="numeric"
                                    dir="ltr"
                                    aria-label={`اصلاح مبلغ مغایرت ${warn.rawName}`}
                                    value={targetValid.amountText}
                                    onChange={(e) =>
                                      updateValidRow(targetValid.rowKey, {
                                        amountText: e.target.value,
                                      })
                                    }
                                    className="w-36 px-2.5 py-1 text-xs font-mono-num border border-amber-300 rounded-md bg-white text-slate-900 text-left focus:outline-none focus:border-teal-600"
                                  />
                                  <button
                                    type="button"
                                    onClick={() =>
                                      updateValidRow(targetValid.rowKey, {
                                        discarded: true,
                                      })
                                    }
                                    className="px-2 py-1 text-[11px] font-medium text-rose-700 bg-white border border-rose-200 hover:bg-rose-50 rounded-md"
                                  >
                                    حذف ردیف
                                  </button>
                                </div>
                              )}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  )}
                </>
              )}
            </div>
          )}

          {activeTab === 'valid' && (
            <div className="border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-3.5 py-2 bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-700 flex items-center justify-between">
                <span>
                  ردیف‌های استخراج‌شده و قابل ویرایش پیش از ثبت ({toPersianDigits(combinedRows.length)} نفر)
                </span>
                <span className="text-slate-500 font-normal">
                  می‌توانید مبلغ یا محل خدمت هر ردیف را همینجا تغییر دهید
                </span>
              </div>
              {validRows.length === 0 && repairedCount === 0 ? (
                <div className="p-6 text-center text-slate-500 text-xs">
                  هنوز ردیف معتبری آماده ثبت نیست. لطفاً به تب «مغایرت‌ها و اصلاح درجا» بروید و ردیف‌ها را اصلاح کنید.
                </div>
              ) : (
                <div className="overflow-x-auto max-h-72">
                  <table className="w-full text-right border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-50/70 border-b border-slate-200 text-[11px] text-slate-500">
                        <th className="py-2 px-3 w-12">ردیف</th>
                        <th className="py-2 px-3">نام و نام خانوادگی</th>
                        <th className="py-2 px-3">محل خدمت / حوزه</th>
                        <th className="py-2 px-3">نوع پرداخت</th>
                        <th className="py-2 px-3">مبلغ ({currency})</th>
                        <th className="py-2 px-3 text-center">وضعیت</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {validRows.map((vr, idx) => {
                        const emp = employeeMap.get(vr.data.employeeId);
                        return (
                          <tr
                            key={vr.rowKey}
                            className={vr.discarded ? 'opacity-50 bg-slate-50' : 'hover:bg-slate-50'}
                          >
                            <td className="py-2 px-3 font-mono-num tabular-nums text-slate-500">
                              {toPersianDigits(idx + 1)}
                            </td>
                            <td className="py-2 px-3 font-semibold text-slate-900">
                              <div>{emp?.fullName ?? vr.data.employeeId}</div>
                              {vr.data.fuzzyMatchedFrom && (
                                <div className="mt-0.5 text-[10px] font-medium text-indigo-700">
                                  تطبیق خودکار (شباهت{' '}
                                  {toPersianDigits(vr.data.matchSimilarity ?? 90)}٪ با «
                                  {vr.data.fuzzyMatchedFrom}»)
                                </div>
                              )}
                            </td>
                            <td className="py-2 px-3">
                              <input
                                type="text"
                                disabled={vr.discarded}
                                value={vr.data.unitType ?? ''}
                                onChange={(e) =>
                                  updateValidRow(vr.rowKey, {
                                    dataPatch: { unitType: e.target.value },
                                  })
                                }
                                placeholder={emp ? resolveUnitType(emp) : ''}
                                className="w-32 px-2 py-1 text-xs border border-slate-200 rounded bg-white text-slate-800 disabled:bg-slate-100"
                              />
                            </td>
                            <td className="py-2 px-3 text-slate-600">
                              {vr.data.mode === 'override' ? 'جایگزین فیش' : 'پرداخت مجزا'}
                            </td>
                            <td className="py-2 px-3">
                              <input
                                type="text"
                                inputMode="numeric"
                                dir="ltr"
                                disabled={vr.discarded}
                                value={vr.amountText}
                                onChange={(e) =>
                                  updateValidRow(vr.rowKey, {
                                    amountText: e.target.value,
                                  })
                                }
                                className="w-32 px-2 py-1 text-xs font-mono-num border border-slate-200 rounded bg-white text-slate-900 text-left disabled:bg-slate-100"
                              />
                            </td>
                            <td className="py-2 px-3 text-center">
                              <button
                                type="button"
                                onClick={() =>
                                  updateValidRow(vr.rowKey, {
                                    discarded: !vr.discarded,
                                  })
                                }
                                className="px-2 py-1 text-[11px] rounded border border-slate-200 hover:bg-slate-100 text-slate-700"
                              >
                                {vr.discarded ? 'بازگردانی' : 'حذف'}
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                      {repairItems.filter(isRepairResolved).map((item) => {
                        const emp = employeeMap.get(item.employeeId);
                        return (
                          <tr key={`repaired-${item.issue.id}`} className="bg-emerald-50/40">
                            <td className="py-2 px-3 font-mono-num text-emerald-700">
                              اصلاح
                            </td>
                            <td className="py-2 px-3 font-semibold text-emerald-950">
                              {emp?.fullName ?? item.employeeId}
                            </td>
                            <td className="py-2 px-3 text-emerald-900">
                              {item.unitType || (emp ? resolveUnitType(emp) : '—')}
                            </td>
                            <td className="py-2 px-3 text-emerald-800">
                              {item.mode === 'override' ? 'جایگزین فیش' : 'پرداخت مجزا'}
                            </td>
                            <td className="py-2 px-3 font-mono-num tabular-nums font-bold text-emerald-950">
                              {formatMoney(getRepairResolvedAmount(item))}
                            </td>
                            <td className="py-2 px-3 text-center text-[11px] font-semibold text-emerald-800">
                              اصلاح‌شده (ردیف {toPersianDigits(item.issue.excelRowNumber)})
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2.5">
          <button
            type="button"
            disabled={combinedRows.length === 0}
            onClick={handleDownloadFixedExcel}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 disabled:opacity-45 disabled:cursor-not-allowed rounded-md transition-colors"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
            <span>دانلود اکسل اصلاح‌شده (.xlsx)</span>
          </button>

          <div className="flex flex-wrap items-center gap-2">
            {unresolvedErrorCount > 0 && combinedRows.length > 0 && (
              <span className="text-[11px] text-amber-800">
                ({toPersianDigits(unresolvedErrorCount)} ردیف اصلاح‌نشده نادیده گرفته می‌شود)
              </span>
            )}
            <button
              type="button"
              onClick={onCancel}
              className="px-4 py-2 text-xs font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 rounded-md transition-colors"
            >
              انصراف (تغییری اعمال نشود)
            </button>
            <button
              type="button"
              disabled={combinedRows.length === 0}
              onClick={handleConfirmClick}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 disabled:opacity-45 disabled:cursor-not-allowed rounded-md transition-colors shadow-xs"
            >
              <Check className="w-4 h-4" aria-hidden="true" />
              <span>تایید و ورود اطلاعات</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
