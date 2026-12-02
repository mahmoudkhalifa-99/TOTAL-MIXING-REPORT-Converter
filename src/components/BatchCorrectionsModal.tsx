import React, { useMemo, useRef, useState } from 'react';
import { X, Upload, Trash2, Plus, Save, FileSpreadsheet, AlertTriangle, CheckCircle2, PencilLine } from 'lucide-react';
import { SheetData } from '../types/converter';
import {
  BatchCorrection,
  BatchCorrectionItem,
  AppliedBatchChange,
  compactKey,
  getBatchRows,
  listSheetFormulas,
  mergeBatchCorrection,
  newCorrectionId,
  readBatchCorrectionFile,
} from '../utils/batchCorrections';

interface BatchCorrectionsModalProps {
  /** the ORIGINAL sheet as read from the report (before any correction) */
  rawSheet: SheetData;
  corrections: BatchCorrection[];
  applied: AppliedBatchChange[];
  unmatchedFormulas: string[];
  onChange: (next: BatchCorrection[]) => void;
  onClose: () => void;
}

type Tab = 'saved' | 'upload' | 'manual';

const fmt = (n: number | null | undefined) =>
  n === null || n === undefined ? '—' : n.toLocaleString('en-US', { minimumFractionDigits: 3, maximumFractionDigits: 3 });

export const BatchCorrectionsModal: React.FC<BatchCorrectionsModalProps> = ({
  rawSheet,
  corrections,
  applied,
  unmatchedFormulas,
  onChange,
  onClose,
}) => {
  const [tab, setTab] = useState<Tab>(corrections.length > 0 ? 'saved' : 'upload');
  const formulas = useMemo(() => listSheetFormulas(rawSheet), [rawSheet]);

  // ----- upload -----
  const fileRef = useRef<HTMLInputElement>(null);
  const [pending, setPending] = useState<BatchCorrection[]>([]);
  const [reading, setReading] = useState(false);
  const [uploadError, setUploadError] = useState('');

  const handleFile = async (file: File | undefined) => {
    if (!file) return;
    setReading(true);
    setUploadError('');
    setPending([]);
    try {
      const found = await readBatchCorrectionFile(file);
      if (found.length === 0) {
        setUploadError(
          'لم أجد جدول تعديل في الملف. لازم يكون فيه عمود الأصناف وعمود Actual (ويفضل عمودين: القديم والجديد) وعنوان الباتشة فوق الجدول.'
        );
      } else {
        // try to map every title to a batch that exists in the report
        setPending(
          found.map((c) => {
            const match = formulas.find((f) => compactKey(f) === compactKey(c.formula));
            return match ? { ...c, formula: match } : c;
          })
        );
      }
    } catch (e: any) {
      setUploadError(e?.message || 'تعذر قراءة الملف.');
    } finally {
      setReading(false);
      if (fileRef.current) fileRef.current.value = '';
    }
  };

  const applyPending = () => {
    let next = corrections;
    pending.forEach((c) => {
      next = mergeBatchCorrection(next, c);
    });
    onChange(next);
    setPending([]);
    setTab('saved');
  };

  // ----- manual -----
  const [manualFormula, setManualFormula] = useState<string>(formulas[0] || '');
  const [edits, setEdits] = useState<Record<string, string>>({});
  const [targetEdits, setTargetEdits] = useState<Record<string, string>>({});
  const [extraRows, setExtraRows] = useState<{ name: string; value: string }[]>([]);

  const batchRows = useMemo(() => getBatchRows(rawSheet, manualFormula), [rawSheet, manualFormula]);
  const savedForManual = corrections.find((c) => compactKey(c.formula) === compactKey(manualFormula));
  const savedValue = (name: string): number | undefined =>
    savedForManual?.items.find((i) => compactKey(i.name) === compactKey(name))?.actual;

  const inputValue = (name: string): string => {
    if (edits[name] !== undefined) return edits[name];
    const sv = savedValue(name);
    return sv !== undefined ? String(sv) : '';
  };

  const savedTarget = (name: string): number | undefined =>
    savedForManual?.items.find((i) => compactKey(i.name) === compactKey(name))?.newTarget;

  const targetInputValue = (name: string): string => {
    if (targetEdits[name] !== undefined) return targetEdits[name];
    const st = savedTarget(name);
    return st !== undefined ? String(st) : '';
  };

  const toNumber = (raw: string): number | undefined => {
    const t = raw.trim().replace(/,/g, '');
    if (t === '') return undefined;
    const v = parseFloat(t);
    return Number.isFinite(v) ? v : undefined;
  };

  const saveManual = () => {
    const items: BatchCorrectionItem[] = [];
    batchRows.forEach((r) => {
      const actual = toNumber(inputValue(r.name));
      const newTarget = toNumber(targetInputValue(r.name));
      if (actual === undefined && newTarget === undefined) return;
      items.push({ name: r.name, actual, newTarget, oldActual: r.actual, target: r.target });
    });
    extraRows.forEach((r) => {
      const v = parseFloat(r.value.replace(/,/g, ''));
      if (r.name.trim() && Number.isFinite(v)) items.push({ name: r.name.trim(), actual: v });
    });
    if (items.length === 0) return;
    onChange(
      mergeBatchCorrection(corrections, {
        id: newCorrectionId(),
        formula: manualFormula,
        items,
        source: 'manual',
        createdAt: Date.now(),
      })
    );
    setEdits({});
    setTargetEdits({});
    setExtraRows([]);
    setTab('saved');
  };

  const removeCorrection = (id: string) => onChange(corrections.filter((c) => c.id !== id));

  const tabBtn = (t: Tab, label: string) => (
    <button
      type="button"
      onClick={() => setTab(t)}
      className={`px-4 py-2 text-xs font-bold rounded-lg transition-colors cursor-pointer ${
        tab === t ? 'bg-slate-900 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
      }`}
    >
      {label}
    </button>
  );

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-3 print:hidden"
      dir="rtl"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className="bg-white rounded-2xl shadow-2xl w-full max-w-3xl flex flex-col overflow-hidden"
        style={{ maxHeight: 'calc(var(--app-vh, 1vh) * 90)' }}
        role="dialog"
        aria-label="تعديل الباتش"
      >
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200">
          <div>
            <div className="text-base font-extrabold text-slate-900 flex items-center gap-2">
              <PencilLine className="w-4 h-4 text-emerald-600" />
              <span>تعديل الباتش</span>
            </div>
            <div className="text-[11px] text-slate-500 mt-0.5">
              استبدال الفعلي (Actual) أو الـ Target لأصناف باتشة معيّنة، والتقارير كلها بتتحسب بعد التعديل.
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg hover:bg-slate-100 text-slate-500 cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="flex items-center gap-2 px-5 py-3 border-b border-slate-100">
          {tabBtn('saved', `التعديلات المطبّقة (${corrections.length})`)}
          {tabBtn('upload', 'رفع ملف تعديل (Excel / PDF)')}
          {tabBtn('manual', 'تعديل يدوي')}
        </div>

        <div className="overflow-y-auto px-5 py-4 flex-1">
          {/* ---------------- saved ---------------- */}
          {tab === 'saved' && (
            <div className="space-y-3">
              {corrections.length === 0 && (
                <p className="text-sm text-slate-500 text-center py-8">
                  مفيش تعديلات حالياً. ارفع ملف التعديل أو اعدّل الباتشة يدوي.
                </p>
              )}
              {unmatchedFormulas.length > 0 && (
                <div className="flex items-start gap-2 text-xs bg-amber-50 border border-amber-200 text-amber-900 rounded-lg p-3">
                  <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span>
                    تعديلات على باتشات مش موجودة في التقرير الحالي (مش مطبّقة): <b>{unmatchedFormulas.join('، ')}</b>
                  </span>
                </div>
              )}
              {corrections.map((c) => {
                const changes = applied.filter((a) => compactKey(a.formula) === compactKey(c.formula));
                const inReport = formulas.some((f) => compactKey(f) === compactKey(c.formula));
                return (
                  <div key={c.id} className="border border-slate-200 rounded-xl overflow-hidden">
                    <div className="flex items-center justify-between bg-slate-50 px-4 py-2.5">
                      <div className="flex items-center gap-2 flex-wrap">
                        <span className="font-extrabold text-sm text-slate-900" dir="ltr">
                          {c.formula}
                        </span>
                        <span className="text-[11px] px-2 py-0.5 rounded-full bg-slate-200 text-slate-700 font-bold">
                          {c.source === 'file' ? `ملف: ${c.fileName || ''}` : 'يدوي'}
                        </span>
                        {inReport ? (
                          <span className="text-[11px] px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 font-bold flex items-center gap-1">
                            <CheckCircle2 className="w-3 h-3" /> مطبّق ({changes.length} تغيير)
                          </span>
                        ) : (
                          <span className="text-[11px] px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 font-bold">
                            غير موجودة في التقرير الحالي
                          </span>
                        )}
                      </div>
                      <button
                        type="button"
                        onClick={() => removeCorrection(c.id)}
                        className="p-1.5 text-rose-500 hover:bg-rose-50 rounded-lg cursor-pointer"
                        title="حذف هذا التعديل (يرجع الفعلي الأصلي)"
                        aria-label="حذف التعديل"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                    {changes.length > 0 ? (
                      <table className="w-full text-xs">
                        <thead>
                          <tr className="text-slate-500 border-b border-slate-100">
                            <th className="text-right px-4 py-1.5 font-semibold">الصنف</th>
                            <th className="px-3 py-1.5 font-semibold">القيمة الأصلية</th>
                            <th className="px-3 py-1.5 font-semibold">بعد التعديل</th>
                          </tr>
                        </thead>
                        <tbody>
                          {changes.map((a) => (
                            <tr key={`${a.item}-${a.field}`} className="border-b border-slate-50">
                              <td className="px-4 py-1.5 font-semibold text-slate-800" dir="ltr" style={{ textAlign: 'right' }}>
                                {a.item}{' '}
                                <span className={a.field === 'target' ? 'text-sky-600' : 'text-slate-400'}>
                                  ({a.field === 'target' ? 'Target' : 'Actual'})
                                </span>{' '}
                                {a.added && <span className="text-emerald-600">(صنف مضاف)</span>}
                              </td>
                              <td className="px-3 py-1.5 text-center font-mono text-slate-500" dir="ltr">
                                {fmt(a.from)}
                              </td>
                              <td className="px-3 py-1.5 text-center font-mono font-bold text-emerald-700" dir="ltr">
                                {fmt(a.to)}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    ) : (
                      <p className="px-4 py-2.5 text-xs text-slate-500">
                        {inReport ? 'القيم دي نفس الفعلي الأصلي، فمفيش تغيير.' : '—'}
                      </p>
                    )}
                  </div>
                );
              })}
              {corrections.length > 1 && (
                <button
                  type="button"
                  onClick={() => onChange([])}
                  className="text-xs font-bold text-rose-600 hover:text-rose-700 cursor-pointer"
                >
                  مسح كل التعديلات
                </button>
              )}
            </div>
          )}

          {/* ---------------- upload ---------------- */}
          {tab === 'upload' && (
            <div className="space-y-4">
              <div className="text-xs text-slate-600 leading-6 bg-slate-50 border border-slate-200 rounded-xl p-3">
                ارفع ملف التعديل زي اللي بيوصلك: عنوان الباتشة فوق الجدول (مثلاً <b dir="ltr">Adult Cat 11-8/1</b>)، وجدول
                فيه <b>الأصناف</b> و<b>Target</b> و<b>Actual القديم</b> و<b>Actual الجديد</b>. التطبيق بياخد الـ
                <b> الجديد </b>ويستبدل بيه الفعلي في نفس الباتشة. الأصناف اللي مش مذكورة في الملف بتفضل زي ما هي.
              </div>
              <input
                ref={fileRef}
                type="file"
                accept=".xlsx,.xls,.csv,.pdf"
                className="hidden"
                onChange={(e) => handleFile(e.target.files?.[0])}
              />
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                disabled={reading}
                className="w-full border-2 border-dashed border-slate-300 hover:border-emerald-500 hover:bg-emerald-50/40 rounded-xl py-8 flex flex-col items-center gap-2 text-slate-600 transition-colors cursor-pointer disabled:opacity-60"
              >
                <Upload className="w-6 h-6 text-emerald-600" />
                <span className="text-sm font-bold">{reading ? 'جاري قراءة الملف...' : 'اختر ملف التعديل'}</span>
                <span className="text-[11px] text-slate-500">Excel (xlsx / xls) · CSV · PDF</span>
              </button>

              {uploadError && (
                <div className="flex items-start gap-2 text-xs bg-rose-50 border border-rose-200 text-rose-800 rounded-lg p-3">
                  <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span>{uploadError}</span>
                </div>
              )}

              {pending.map((c, idx) => {
                const inReport = formulas.some((f) => compactKey(f) === compactKey(c.formula));
                const rows = getBatchRows(rawSheet, c.formula);
                return (
                  <div key={c.id} className="border border-slate-200 rounded-xl overflow-hidden">
                    <div className="bg-slate-50 px-4 py-2.5 flex items-center gap-3 flex-wrap">
                      <span className="text-xs font-bold text-slate-700">الباتشة:</span>
                      <select
                        value={inReport ? formulas.find((f) => compactKey(f) === compactKey(c.formula)) : '__custom__'}
                        onChange={(e) => {
                          const v = e.target.value;
                          setPending(pending.map((p, i) => (i === idx && v !== '__custom__' ? { ...p, formula: v } : p)));
                        }}
                        className="text-xs font-bold border border-slate-300 rounded-lg px-2 py-1 bg-white"
                        dir="ltr"
                      >
                        {!inReport && <option value="__custom__">{c.formula} (غير موجودة في التقرير)</option>}
                        {formulas.map((f) => (
                          <option key={f} value={f}>
                            {f}
                          </option>
                        ))}
                      </select>
                      {inReport ? (
                        <span className="text-[11px] text-emerald-700 font-bold flex items-center gap-1">
                          <CheckCircle2 className="w-3 h-3" /> موجودة في التقرير
                        </span>
                      ) : (
                        <span className="text-[11px] text-amber-700 font-bold">اختار الباتشة الصح من القائمة</span>
                      )}
                    </div>
                    <table className="w-full text-xs">
                      <thead>
                        <tr className="text-slate-500 border-b border-slate-100">
                          <th className="text-right px-4 py-1.5 font-semibold">الصنف</th>
                          <th className="px-3 py-1.5 font-semibold">الفعلي في التقرير</th>
                          <th className="px-3 py-1.5 font-semibold">الجديد (من الملف)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {c.items.map((it) => {
                          const cur = rows.find(
                            (r) =>
                              compactKey(r.name) === compactKey(it.name) ||
                              (compactKey(it.name).startsWith(compactKey(r.name)) &&
                                /^\d+$/.test(compactKey(it.name).slice(compactKey(r.name).length)))
                          );
                          const newVal = it.actual ?? cur?.actual ?? 0;
                          const changed = cur ? Math.abs(cur.actual - newVal) > 1e-9 : newVal !== 0;
                          return (
                            <tr key={it.name} className={`border-b border-slate-50 ${changed ? 'bg-amber-50/60' : ''}`}>
                              <td className="px-4 py-1.5 font-semibold text-slate-800" dir="ltr" style={{ textAlign: 'right' }}>
                                {it.name}
                                {!cur && newVal !== 0 && <span className="text-emerald-600"> (هيتضاف)</span>}
                              </td>
                              <td className="px-3 py-1.5 text-center font-mono text-slate-500" dir="ltr">
                                {cur ? fmt(cur.actual) : '—'}
                              </td>
                              <td className="px-3 py-1.5 text-center font-mono font-bold text-emerald-700" dir="ltr">
                                {fmt(newVal)}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                );
              })}

              {pending.length > 0 && (
                <button
                  type="button"
                  onClick={applyPending}
                  className="px-5 py-2 text-sm font-bold text-white bg-emerald-600 hover:bg-emerald-700 rounded-lg flex items-center gap-2 cursor-pointer"
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  <span>تطبيق التعديل على التقارير</span>
                </button>
              )}
            </div>
          )}

          {/* ---------------- manual ---------------- */}
          {tab === 'manual' && (
            <div className="space-y-4">
              {formulas.length === 0 ? (
                <p className="text-sm text-slate-500 text-center py-8">
                  لا توجد باتشات (تركيبات) في التقرير الحالي لتعديلها.
                </p>
              ) : (
                <>
                  <label className="block">
                    <span className="block text-xs font-bold text-slate-700 mb-1">اختر الباتشة</span>
                    <select
                      value={manualFormula}
                      onChange={(e) => {
                        setManualFormula(e.target.value);
                        setEdits({});
                        setTargetEdits({});
                        setExtraRows([]);
                      }}
                      className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm font-bold bg-white"
                      dir="ltr"
                    >
                      {formulas.map((f) => (
                        <option key={f} value={f}>
                          {f}
                        </option>
                      ))}
                    </select>
                  </label>

                  <div className="border border-slate-200 rounded-xl overflow-hidden">
                    <table className="w-full text-xs">
                      <thead>
                        <tr className="bg-slate-50 text-slate-600 border-b border-slate-200">
                          <th className="text-right px-4 py-2 font-semibold">الصنف</th>
                          <th className="px-3 py-2 font-semibold">Target</th>
                          <th className="px-3 py-2 font-semibold">Target الجديد</th>
                          <th className="px-3 py-2 font-semibold">الفعلي الأصلي</th>
                          <th className="px-3 py-2 font-semibold">الفعلي الجديد</th>
                        </tr>
                      </thead>
                      <tbody>
                        {batchRows.map((r) => (
                          <tr key={r.name} className="border-b border-slate-50">
                            <td className="px-4 py-1.5 font-semibold text-slate-800" dir="ltr" style={{ textAlign: 'right' }}>
                              {r.name}
                            </td>
                            <td className="px-3 py-1.5 text-center font-mono text-slate-500" dir="ltr">
                              {fmt(r.target)}
                            </td>
                            <td className="px-3 py-1">
                              <input
                                value={targetInputValue(r.name)}
                                onChange={(e) => setTargetEdits({ ...targetEdits, [r.name]: e.target.value })}
                                placeholder="بدون تعديل"
                                inputMode="decimal"
                                dir="ltr"
                                className="w-full min-w-[90px] text-center font-mono text-xs border border-slate-300 rounded-md px-2 py-1 focus:border-sky-500 focus:ring-1 focus:ring-sky-500 outline-none"
                                aria-label={`Target الجديد - ${r.name}`}
                              />
                            </td>
                            <td className="px-3 py-1.5 text-center font-mono text-slate-700" dir="ltr">
                              {fmt(r.actual)}
                            </td>
                            <td className="px-3 py-1">
                              <input
                                value={inputValue(r.name)}
                                onChange={(e) => setEdits({ ...edits, [r.name]: e.target.value })}
                                placeholder="بدون تعديل"
                                inputMode="decimal"
                                dir="ltr"
                                className="w-full min-w-[90px] text-center font-mono text-xs border border-slate-300 rounded-md px-2 py-1 focus:border-emerald-500 focus:ring-1 focus:ring-emerald-500 outline-none"
                                aria-label={`الفعلي الجديد - ${r.name}`}
                              />
                            </td>
                          </tr>
                        ))}
                        {extraRows.map((r, i) => (
                          <tr key={`extra-${i}`} className="border-b border-slate-50 bg-emerald-50/40">
                            <td className="px-3 py-1" colSpan={4}>
                              <input
                                value={r.name}
                                onChange={(e) =>
                                  setExtraRows(extraRows.map((x, k) => (k === i ? { ...x, name: e.target.value } : x)))
                                }
                                placeholder="اسم صنف جديد (غير موجود في الباتشة)"
                                dir="ltr"
                                className="w-full text-xs border border-slate-300 rounded-md px-2 py-1 outline-none focus:border-emerald-500"
                              />
                            </td>
                            <td className="px-3 py-1">
                              <input
                                value={r.value}
                                onChange={(e) =>
                                  setExtraRows(extraRows.map((x, k) => (k === i ? { ...x, value: e.target.value } : x)))
                                }
                                placeholder="الكمية"
                                inputMode="decimal"
                                dir="ltr"
                                className="w-full text-center font-mono text-xs border border-slate-300 rounded-md px-2 py-1 outline-none focus:border-emerald-500"
                              />
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={saveManual}
                      className="px-5 py-2 text-sm font-bold text-white bg-emerald-600 hover:bg-emerald-700 rounded-lg flex items-center gap-2 cursor-pointer"
                    >
                      <Save className="w-4 h-4" />
                      <span>حفظ التعديل</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setExtraRows([...extraRows, { name: '', value: '' }])}
                      className="px-4 py-2 text-xs font-bold bg-white text-slate-700 border border-slate-200 hover:bg-slate-50 rounded-lg flex items-center gap-1.5 cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>إضافة صنف للباتشة</span>
                    </button>
                  </div>
                </>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
