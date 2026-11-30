import React, { useMemo, useRef, useState } from 'react';
import {
  X,
  Database,
  Plus,
  Upload,
  Download,
  FileSpreadsheet,
  Trash2,
  Pencil,
  Search,
  Check,
  AlertTriangle,
  Loader2,
  Cloud,
} from 'lucide-react';
import {
  CloudCatalogItem,
  addCatalogItems,
  catalogItemId,
  deleteCatalogItem,
  downloadCatalogTemplate,
  exportCatalogToExcel,
  parseCatalogExcel,
  replaceCatalogItem,
  useCloudCatalog,
} from '../utils/catalogCloud';
import { DriveCodeEntry } from '../utils/driveCodesCatalog';

interface CatalogManagerModalProps {
  isOpen: boolean;
  onClose: () => void;
}

const emptyForm = { jdeCode: '', driveCode: '', name: '' };

export const CatalogManagerModal: React.FC<CatalogManagerModalProps> = ({ isOpen, onClose }) => {
  const cloud = useCloudCatalog();
  const [search, setSearch] = useState('');
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState(emptyForm);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [formError, setFormError] = useState('');
  const [busy, setBusy] = useState(false);
  const [toast, setToast] = useState<{ kind: 'ok' | 'err'; text: string } | null>(null);
  const [pending, setPending] = useState<{ entries: DriveCodeEntry[]; skipped: number; fileName: string } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const existingIds = useMemo(() => new Set(cloud.items.map((i) => i.id)), [cloud.items]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return cloud.items;
    return cloud.items.filter(
      (i) =>
        i.name.toLowerCase().includes(q) ||
        i.jdeCode.toLowerCase().includes(q) ||
        i.driveCode.toLowerCase().includes(q)
    );
  }, [cloud.items, search]);

  if (!isOpen) return null;

  const flash = (kind: 'ok' | 'err', text: string) => {
    setToast({ kind, text });
    setTimeout(() => setToast(null), 4500);
  };

  const resetForm = () => {
    setForm(emptyForm);
    setEditingId(null);
    setFormError('');
    setShowForm(false);
  };

  const startEdit = (item: CloudCatalogItem) => {
    setForm({ jdeCode: item.jdeCode, driveCode: item.driveCode, name: item.name });
    setEditingId(item.id);
    setFormError('');
    setShowForm(true);
  };

  const submitForm = async (e: React.FormEvent) => {
    e.preventDefault();
    const name = form.name.trim();
    const jdeCode = form.jdeCode.trim();
    const driveCode = form.driveCode.trim();
    if (!name) return setFormError('اكتب اسم الصنف');
    if (!jdeCode && !driveCode) return setFormError('اكتب كود الصنف أو كود الدريف على الأقل');

    const entry: DriveCodeEntry = { name, jdeCode, driveCode };
    const newId = catalogItemId(entry);
    if (!editingId && existingIds.has(newId)) {
      return setFormError('هذا الصنف (بنفس الكود والاسم) موجود بالفعل. استخدم زر التعديل لتغييره.');
    }

    setBusy(true);
    try {
      if (editingId) await replaceCatalogItem(editingId, entry);
      else await addCatalogItems([entry]);
      flash('ok', editingId ? 'تم تحديث الصنف في قاعدة البيانات' : 'تمت إضافة الصنف إلى قاعدة البيانات');
      resetForm();
    } catch {
      setFormError('تعذر الحفظ. تأكد من الاتصال بالإنترنت ومن قواعد الأمان في Firebase.');
    } finally {
      setBusy(false);
    }
  };

  const handleDelete = async (item: CloudCatalogItem) => {
    if (!window.confirm(`حذف الصنف "${item.name}" من قاعدة البيانات؟`)) return;
    try {
      await deleteCatalogItem(item.id);
      flash('ok', 'تم حذف الصنف');
    } catch {
      flash('err', 'تعذر حذف الصنف');
    }
  };

  const handleFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true);
    try {
      const result = await parseCatalogExcel(file);
      if (result.entries.length === 0) {
        flash('err', 'لم يتم العثور على أصناف صالحة. تأكد أن الأعمدة: كود الصنف | كود درايف | اسم الصنف');
      } else {
        setPending({ ...result, fileName: file.name });
      }
    } catch {
      flash('err', 'تعذر قراءة ملف الإكسيل');
    } finally {
      setBusy(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const confirmImport = async () => {
    if (!pending) return;
    setBusy(true);
    try {
      const n = await addCatalogItems(pending.entries);
      flash('ok', `تم حفظ ${n} صنف في قاعدة البيانات`);
      setPending(null);
    } catch {
      flash('err', 'تعذر الحفظ. تأكد من الاتصال بالإنترنت ومن قواعد الأمان في Firebase.');
    } finally {
      setBusy(false);
    }
  };

  const newCount = pending ? pending.entries.filter((e) => !existingIds.has(catalogItemId(e))).length : 0;

  const statusPill =
    cloud.status === 'online' ? (
      <span className="inline-flex items-center gap-1 text-[11px] font-bold text-emerald-700 bg-emerald-50 border border-emerald-200 rounded-full px-2 py-0.5">
        <Cloud className="w-3 h-3" /> متصل
      </span>
    ) : cloud.status === 'connecting' ? (
      <span className="inline-flex items-center gap-1 text-[11px] font-bold text-amber-700 bg-amber-50 border border-amber-200 rounded-full px-2 py-0.5">
        <Loader2 className="w-3 h-3 animate-spin" /> جاري الاتصال
      </span>
    ) : (
      <span className="inline-flex items-center gap-1 text-[11px] font-bold text-rose-700 bg-rose-50 border border-rose-200 rounded-full px-2 py-0.5">
        <AlertTriangle className="w-3 h-3" /> غير متصل
      </span>
    );

  const btn =
    'px-3 py-1.5 text-xs font-bold rounded-lg border flex items-center gap-1.5 transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed';
  const inputCls =
    'w-full border border-slate-300 rounded-lg px-2.5 py-1.5 text-sm outline-none focus:border-emerald-500 focus:ring-1 focus:ring-emerald-500 bg-white';

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs" dir="rtl">
      <div className="bg-white rounded-xl shadow-xl border border-slate-200 w-full max-w-4xl max-h-[calc(var(--app-vh,1vh)*90)] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="p-4 sm:p-5 border-b border-slate-200 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-lg bg-emerald-50 border border-emerald-200 flex items-center justify-center">
              <Database className="w-4.5 h-4.5 text-emerald-700" />
            </div>
            <div>
              <h3 className="text-sm font-extrabold text-slate-900 flex items-center gap-2">
                قاعدة بيانات الأصناف
                {statusPill}
              </h3>
              <p className="text-[11px] text-slate-500">
                كل ما تضيفه هنا يُحفظ على Firebase ويظهر في كل التقارير وعلى أي جهاز · {cloud.items.length} صنف
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded-lg cursor-pointer"
            aria-label="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {cloud.status === 'error' && (
          <div className="mx-4 sm:mx-5 mt-3 p-3 rounded-lg bg-rose-50 border border-rose-200 text-xs text-rose-800 leading-6">
            <b>تعذر الاتصال بقاعدة البيانات:</b> {cloud.error}
          </div>
        )}

        {/* Toolbar */}
        <div className="px-4 sm:px-5 pt-3 flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => {
              if (showForm) resetForm();
              else {
                setEditingId(null);
                setForm(emptyForm);
                setShowForm(true);
              }
            }}
            className={`${btn} text-white bg-slate-900 hover:bg-slate-800 border-slate-900`}
          >
            {showForm ? <X className="w-3.5 h-3.5" /> : <Plus className="w-3.5 h-3.5" />}
            <span>{showForm ? 'إلغاء' : 'إضافة صنف جديد'}</span>
          </button>

          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            className="hidden"
            onChange={handleFile}
          />
          <button
            type="button"
            disabled={busy}
            onClick={() => fileInputRef.current?.click()}
            className={`${btn} text-white bg-emerald-600 hover:bg-emerald-700 border-emerald-600`}
          >
            <Upload className="w-3.5 h-3.5" />
            <span>استيراد أصناف من إكسيل</span>
          </button>

          <button type="button" onClick={downloadCatalogTemplate} className={`${btn} bg-white text-slate-700 border-slate-200 hover:bg-slate-50`}>
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>تنزيل نموذج الإكسيل</span>
          </button>
          <button
            type="button"
            disabled={cloud.items.length === 0}
            onClick={() => exportCatalogToExcel(cloud.items)}
            className={`${btn} bg-white text-slate-700 border-slate-200 hover:bg-slate-50`}
          >
            <Download className="w-3.5 h-3.5" />
            <span>تصدير القاعدة</span>
          </button>

          <div className="relative mr-auto min-w-[200px] flex-1 sm:flex-none sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute right-2.5 top-1/2 -translate-y-1/2" />
            <input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="بحث بالاسم أو الكود..."
              className={`${inputCls} pr-8`}
            />
          </div>
        </div>

        {/* Add / edit form */}
        {showForm && (
          <form onSubmit={submitForm} className="mx-4 sm:mx-5 mt-3 p-3.5 bg-slate-50 border border-slate-200 rounded-xl">
            <div className="text-xs font-extrabold text-slate-900 mb-2.5">
              {editingId ? 'تعديل الصنف' : 'إضافة صنف جديد إلى قاعدة البيانات'}
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
              <label className="block">
                <span className="block text-[11px] font-bold text-slate-700 mb-1">كود الصنف</span>
                <input
                  className={inputCls}
                  dir="ltr"
                  value={form.jdeCode}
                  onChange={(e) => setForm({ ...form, jdeCode: e.target.value })}
                  placeholder="مثال: 11342"
                />
              </label>
              <label className="block">
                <span className="block text-[11px] font-bold text-slate-700 mb-1">كود درايف</span>
                <input
                  className={inputCls}
                  dir="ltr"
                  value={form.driveCode}
                  onChange={(e) => setForm({ ...form, driveCode: e.target.value })}
                  placeholder="مثال: 1"
                />
              </label>
              <label className="block">
                <span className="block text-[11px] font-bold text-slate-700 mb-1">
                  اسم الصنف <span className="text-rose-600">*</span>
                </span>
                <input
                  className={inputCls}
                  dir="ltr"
                  value={form.name}
                  onChange={(e) => setForm({ ...form, name: e.target.value })}
                  placeholder="مثال: Corn"
                  autoFocus
                />
              </label>
            </div>
            {formError && <p className="text-xs font-bold text-rose-600 mt-2">{formError}</p>}
            <div className="mt-3 flex items-center gap-2">
              <button
                type="submit"
                disabled={busy}
                className={`${btn} text-white bg-emerald-600 hover:bg-emerald-700 border-emerald-600`}
              >
                {busy ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Check className="w-3.5 h-3.5" />}
                <span>{editingId ? 'حفظ التعديل' : 'حفظ في قاعدة البيانات'}</span>
              </button>
              <button type="button" onClick={resetForm} className={`${btn} bg-white text-slate-700 border-slate-200 hover:bg-slate-50`}>
                إلغاء
              </button>
            </div>
          </form>
        )}

        {/* Import preview */}
        {pending && (
          <div className="mx-4 sm:mx-5 mt-3 p-3.5 bg-emerald-50 border border-emerald-200 rounded-xl">
            <div className="text-xs font-extrabold text-emerald-900">
              ملف: {pending.fileName} — تم العثور على {pending.entries.length} صنف
              <span className="font-semibold text-emerald-800">
                {' '}
                ({newCount} جديد، {pending.entries.length - newCount} موجود وسيتم تحديثه
                {pending.skipped > 0 ? `، ${pending.skipped} صف تم تخطيه` : ''})
              </span>
            </div>
            <ul className="mt-2 text-[11px] text-slate-700 grid grid-cols-1 sm:grid-cols-2 gap-x-6" dir="ltr">
              {pending.entries.slice(0, 6).map((e) => (
                <li key={catalogItemId(e)} className="flex justify-between gap-3 border-b border-emerald-100 py-0.5">
                  <span className="truncate">{e.name}</span>
                  <span className="font-mono shrink-0">
                    {e.jdeCode || '-'} / {e.driveCode || '-'}
                  </span>
                </li>
              ))}
            </ul>
            {pending.entries.length > 6 && (
              <p className="text-[11px] text-slate-500 mt-1">… و {pending.entries.length - 6} صنف آخر</p>
            )}
            <div className="mt-3 flex items-center gap-2">
              <button
                type="button"
                disabled={busy}
                onClick={confirmImport}
                className={`${btn} text-white bg-emerald-600 hover:bg-emerald-700 border-emerald-600`}
              >
                {busy ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Check className="w-3.5 h-3.5" />}
                <span>حفظ الكل في قاعدة البيانات</span>
              </button>
              <button type="button" onClick={() => setPending(null)} className={`${btn} bg-white text-slate-700 border-slate-200 hover:bg-slate-50`}>
                إلغاء
              </button>
            </div>
          </div>
        )}

        {toast && (
          <div
            className={`mx-4 sm:mx-5 mt-3 px-3 py-2 rounded-lg text-xs font-bold border ${
              toast.kind === 'ok'
                ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                : 'bg-rose-50 text-rose-800 border-rose-200'
            }`}
            role="status"
          >
            {toast.text}
          </div>
        )}

        {/* Table */}
        <div className="flex-1 overflow-auto p-4 sm:p-5">
          <table className="w-full text-sm border-collapse">
            <thead className="sticky top-0 bg-slate-900 text-white text-xs">
              <tr>
                <th className="px-3 py-2 text-right font-bold w-[18%]">كود الصنف</th>
                <th className="px-3 py-2 text-right font-bold w-[18%]">كود درايف</th>
                <th className="px-3 py-2 text-right font-bold">اسم الصنف</th>
                <th className="px-3 py-2 w-20" />
              </tr>
            </thead>
            <tbody>
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={4} className="px-3 py-10 text-center text-slate-500 text-xs">
                    {cloud.status === 'connecting'
                      ? 'جاري تحميل البيانات...'
                      : cloud.items.length === 0
                      ? 'لا توجد أصناف مضافة بعد. أضف صنفاً أو استورد ملف إكسيل.'
                      : 'لا توجد نتائج مطابقة للبحث.'}
                  </td>
                </tr>
              ) : (
                filtered.map((item) => (
                  <tr key={item.id} className="border-b border-slate-100 hover:bg-slate-50">
                    <td className="px-3 py-2 font-mono text-xs" dir="ltr">
                      <div className="text-right">{item.jdeCode || '-'}</div>
                    </td>
                    <td className="px-3 py-2 font-mono text-xs" dir="ltr">
                      <div className="text-right">{item.driveCode || '-'}</div>
                    </td>
                    <td className="px-3 py-2 font-semibold text-slate-900" dir="auto">
                      {item.name}
                    </td>
                    <td className="px-2 py-1.5">
                      <div className="flex items-center justify-end gap-1">
                        <button
                          type="button"
                          onClick={() => startEdit(item)}
                          className="p-1.5 text-slate-500 hover:text-emerald-700 hover:bg-emerald-50 rounded cursor-pointer"
                          title="تعديل"
                          aria-label={`تعديل ${item.name}`}
                        >
                          <Pencil className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDelete(item)}
                          className="p-1.5 text-slate-500 hover:text-rose-700 hover:bg-rose-50 rounded cursor-pointer"
                          title="حذف"
                          aria-label={`حذف ${item.name}`}
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
