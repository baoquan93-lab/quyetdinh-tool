import { useState, useRef, useEffect, useCallback, useMemo } from "react";
import PizZip from "pizzip";
import Docxtemplater from "docxtemplater";
import fileSaver from "file-saver";
import { renderAsync } from "docx-preview";
import html2canvas from "html2canvas";
import jsPDF from "jspdf";
import * as XLSX from "xlsx";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { Card } from "@/components/ui/card";
import {
  Users,
  Plus,
  FileText,
  FileDown,
  Trash2,
  Download,
  Upload,
  Sparkles,
  Loader2,
  MoreHorizontal,
  Save,
  History,
} from "lucide-react";
import {
  DropdownMenu,
  DropdownMenuTrigger,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuSeparator,
} from "@/components/ui/dropdown-menu";
import { extractDeNghi } from "@/lib/extract-de-nghi.functions";
import { toast } from "sonner";

const { saveAs } = fileSaver;

type Person = {
  hoTen: string;
  gioiTinh: "Ông" | "Bà";
  chucDanh: string;
  donVi: string;
};

type Contact = {
  hoTen: string;
  chucDanh: string;
  banMa: string;
  gioiTinh: string;
};

type Sep = {
  hoTen: string;
  chucDanh: string;
  phuTrachBan: string;
  gioiTinh: string;
};

const BAN_OPTIONS = [
  { full: "Ban Thương mại Pháp chế", abbr: "TMPC" },
  { full: "Ban Quản lý Nguồn khí", abbr: "QLNK" },
  { full: "Ban Tổ chức Nhân sự", abbr: "TCNS" },
  { full: "Ban Kế toán", abbr: "KT" },
  { full: "Ban Tài chính", abbr: "TC" },
  { full: "Ban Kế hoạch", abbr: "KH" },
  { full: "Văn phòng", abbr: "VP" },
  { full: "Trung tâm ĐĐK", abbr: "ĐĐK" },
];

const CHUC_DANH_OPTIONS = [
  "Tổng Giám đốc",
  "Phó Tổng Giám đốc",
  "Kế toán trưởng",
  "Trưởng Ban",
  "Phó Trưởng Ban",
  "Trưởng Trung tâm",
  "Chuyên viên chính",
  "Chuyên viên",
  "Kỹ sư",
  "Trợ lý TGĐ",
  "Thư ký TGĐ",
];

const DEFAULT_SO_QD = " ".repeat(40);

function fmtDate(d: string) {
  if (!d) return "";
  const [y, m, day] = d.split("-");
  return `${parseInt(day)}/${parseInt(m)}/${y}`;
}

async function loadTemplateDefault(n: 1 | 2 | 3): Promise<ArrayBuffer> {
  const res = await fetch(`/templates/template${n}.docx`);
  if (!res.ok) throw new Error("Không tải được template");
  return await res.arrayBuffer();
}

function buildDoc(templateBuf: ArrayBuffer, data: Record<string, unknown>): Blob {
  const zip = new PizZip(templateBuf);
  const doc = new Docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    delimiters: { start: "{", end: "}" },
  });
  doc.render(data);
  return doc.getZip().generate({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
}

async function downloadFromUrl(url: string, filename: string) {
  const res = await fetch(url);
  const blob = await res.blob();
  saveAs(blob, filename);
}

const TPL_STORE_KEY = "qd_template_overrides_v1";
const HISTORY_KEY = "qd_history_v1";
const HISTORY_MAX = 10;

type HistorySnapshot = {
  soQD: string;
  tuNgay: string;
  denNgay: string;
  banIdx: string;
  diaDiem: string;
  phuongTien: string;
  nguoiBaoCaoIdx: string;
  lyDo: string;
  nguoiKy: string;
  people: Person[];
};

type HistoryItem = {
  id: string;
  savedAt: number;
  label: string;
  data: HistorySnapshot;
};

function loadHistory(): HistoryItem[] {
  try {
    const raw = localStorage.getItem(HISTORY_KEY);
    if (!raw) return [];
    const arr = JSON.parse(raw);
    return Array.isArray(arr) ? arr : [];
  } catch {
    return [];
  }
}

function saveHistoryToStorage(items: HistoryItem[]) {
  try {
    localStorage.setItem(HISTORY_KEY, JSON.stringify(items));
  } catch {
    // ignore
  }
}

function loadOverrides(): Record<string, string> {
  try {
    return JSON.parse(localStorage.getItem(TPL_STORE_KEY) || "{}");
  } catch {
    return {};
  }
}

function base64ToBuf(b64: string): ArrayBuffer {
  const bin = atob(b64);
  const buf = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) buf[i] = bin.charCodeAt(i);
  return buf.buffer;
}

function bufToBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf);
  let s = "";
  for (let i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
  return btoa(s);
}

function fileToBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const s = reader.result as string;
      const idx = s.indexOf(",");
      resolve(idx >= 0 ? s.slice(idx + 1) : s);
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

export function QuyetDinhTool() {
  const [soQD, setSoQD] = useState(DEFAULT_SO_QD);
  const [tuNgay, setTuNgay] = useState("");
  const [denNgay, setDenNgay] = useState("");
  const [banIdx, setBanIdx] = useState<string>("0");
  const [diaDiem, setDiaDiem] = useState("Hà Nội");
  const [phuongTien, setPhuongTien] = useState("Máy bay, ô tô");
  const [nguoiBaoCaoIdx, setNguoiBaoCaoIdx] = useState<string>("0");
  const [lyDo, setLyDo] = useState("");
  const [nguoiKy, setNguoiKy] = useState("");
  const [people, setPeople] = useState<Person[]>([
    { hoTen: "", gioiTinh: "Ông", chucDanh: "", donVi: "" },
  ]);
  const [contacts, setContacts] = useState<Contact[]>([]);
  const [seps, setSeps] = useState<Sep[]>([]);
  const [tplOverrides, setTplOverrides] = useState<Record<string, string>>(loadOverrides());
  const [history, setHistory] = useState<HistoryItem[]>(() => loadHistory());

  const [busy, setBusy] = useState(false);
  const [aiBusy, setAiBusy] = useState(false);
  const previewRef = useRef<HTMLDivElement>(null);
  const previewScrollRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const aiInputRef = useRef<HTMLInputElement>(null);
  const tplInput1 = useRef<HTMLInputElement>(null);
  const tplInput2 = useRef<HTMLInputElement>(null);
  const tplInput3 = useRef<HTMLInputElement>(null);

  const templateN: 1 | 2 | 3 =
    people.length === 1 ? 1 : people.length <= 4 ? 2 : 3;
  const ban = banIdx ? BAN_OPTIONS[parseInt(banIdx)] : null;

  async function loadTemplate(n: 1 | 2 | 3): Promise<ArrayBuffer> {
    const override = tplOverrides[String(n)];
    if (override) return base64ToBuf(override);
    return loadTemplateDefault(n);
  }

  const buildData = useCallback((): Record<string, unknown> => {
    const nbcIdx = nguoiBaoCaoIdx ? parseInt(nguoiBaoCaoIdx) : 0;
    const nbc = people[nbcIdx] || people[0];
    const nguoiBaoCaoStr = nbc
      ? `${nbc.gioiTinh.toLowerCase()} ${nbc.hoTen}`
      : "";

    const banAbbr = [
      ...new Set(
        people
          .map((p) => p.donVi?.trim())
          .filter((v): v is string => !!v)
          .filter((v) => !["KT", "VP", "BTGD"].includes(v)),
      ),
    ].join(", ");

    const lyDoLines = lyDo
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean);
    const lyDoFormatted = lyDoLines
      .map((s, idx) => {
        const clean = s.replace(/^[-•*\s]+/, "");
        const withPunc = /[.;,]$/.test(clean) ? clean : `${clean};`;
        return idx === 0 ? withPunc : `- ${withPunc}`;
      })
      .join("\n");
    const lyDoTitleStr = (lyDoLines[0] || "").replace(/[.;,]$/, "");

    const today = new Date();
    const common = {
      soQD: soQD && soQD.trim() ? soQD : DEFAULT_SO_QD,
      ngayKy: String(today.getDate()).padStart(2, "0"),
      thangKy: String(today.getMonth() + 1).padStart(2, "0"),
      namKy: String(today.getFullYear()),
      banChuyenMon: ban?.full || "",
      banAbbr,
      diaDiem,
      phuongTien,
      tuNgay: fmtDate(tuNgay),
      denNgay: fmtDate(denNgay),
      lyDo: lyDoFormatted,
      lyDoTitle: lyDoTitleStr,
      nguoiBaoCao: nguoiBaoCaoStr,
      nguoiKy: nguoiKy || "",
    };
    if (templateN === 1) {
      const p = people[0];
      return {
        ...common,
        gioiTinh: p.gioiTinh.toLowerCase(),
        gioiTinhHoa: p.gioiTinh,
        hoTen: p.hoTen,
        chucDanh: p.chucDanh,
      };
    }
    if (templateN === 2) {
      return {
        ...common,
        danhSach: people.map((p, i) => ({
          prefix: i === 0 ? "" : "\n",
          hoTen: `${p.gioiTinh} ${p.hoTen}`,
          chucDanh: p.chucDanh,
          sep: i === people.length - 1 ? "." : ";",
        })),
      };
    }
    return {
      ...common,
      danhSach: people.map((p, i) => ({
        stt: i + 1,
        hoTen: `${p.gioiTinh} ${p.hoTen}`,
        chucDanh: p.chucDanh,
        donVi: p.donVi,
      })),
    };
  }, [soQD, ban, diaDiem, phuongTien, tuNgay, denNgay, lyDo, nguoiBaoCaoIdx, nguoiKy, people, templateN]);

  const generate = useCallback(async (): Promise<Blob> => {
    const buf = await loadTemplate(templateN);
    return buildDoc(buf, buildData());
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [buildData, templateN, tplOverrides]);

  const renderPreview = useCallback(async () => {
    if (!previewRef.current) return;
    try {
      const blob = await generate();
      previewRef.current.innerHTML = "";
      await renderAsync(blob, previewRef.current, undefined, {
        className: "docx-preview",
        inWrapper: true,
      });
      // fit to container (retry a couple frames — layout can lag)
      requestAnimationFrame(() => fitPreview());
      setTimeout(() => fitPreview(), 60);
      setTimeout(() => fitPreview(), 250);
    } catch (e) {
      console.error(e);
      if (previewRef.current) {
        previewRef.current.innerHTML = `<div style="padding:16px;color:#b00">Không thể xem trước: ${
          (e as Error).message
        }</div>`;
      }
    }
  }, [generate]);

  useEffect(() => {
    const id = setTimeout(() => {
      renderPreview();
    }, 200);
    return () => clearTimeout(id);
  }, [renderPreview]);

  // Auto-suggest người ký when ban / seps change
  useEffect(() => {
    if (!seps.length || !ban) return;
    const top = nguoiKySuggestions[0];
    if (top?.match && !nguoiKy) {
      setNguoiKy(top.s.hoTen);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [banIdx, seps]);

  // Auto-sync ban chuyên môn theo đơn vị người đầu tiên trong danh sách
  useEffect(() => {
    const abbr = people[0]?.donVi?.trim();
    if (!abbr) return;
    const idx = BAN_OPTIONS.findIndex((b) => b.abbr === abbr);
    if (idx >= 0 && String(idx) !== banIdx) setBanIdx(String(idx));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [people[0]?.donVi]);

  function saveToHistory() {
    const snapshot: HistorySnapshot = {
      soQD,
      tuNgay,
      denNgay,
      banIdx,
      diaDiem,
      phuongTien,
      nguoiBaoCaoIdx,
      lyDo,
      nguoiKy,
      people,
    };
    const labelSo = soQD && soQD.trim() ? soQD.trim() : "(chưa có số QĐ)";
    const labelPerson = people[0]?.hoTen?.trim() || "(chưa nhập người)";
    const item: HistoryItem = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      savedAt: Date.now(),
      label: `${labelSo} — ${labelPerson}`,
      data: snapshot,
    };
    const next = [item, ...history].slice(0, HISTORY_MAX);
    setHistory(next);
    saveHistoryToStorage(next);
    toast.success("Đã lưu vào lịch sử.");
  }

  function loadFromHistory(id: string) {
    const item = history.find((h) => h.id === id);
    if (!item) return;
    const d = item.data;
    setSoQD(d.soQD ?? DEFAULT_SO_QD);
    setTuNgay(d.tuNgay ?? "");
    setDenNgay(d.denNgay ?? "");
    setBanIdx(d.banIdx ?? "0");
    setDiaDiem(d.diaDiem ?? "");
    setPhuongTien(d.phuongTien ?? "");
    setNguoiBaoCaoIdx(d.nguoiBaoCaoIdx ?? "0");
    setLyDo(d.lyDo ?? "");
    setNguoiKy(d.nguoiKy ?? "");
    setPeople(
      d.people?.length
        ? d.people
        : [{ hoTen: "", gioiTinh: "Ông", chucDanh: "", donVi: "" }],
    );
    toast.success("Đã tải quyết định từ lịch sử.");
  }

  function deleteHistoryItem(id: string) {
    const next = history.filter((h) => h.id !== id);
    setHistory(next);
    saveHistoryToStorage(next);
  }

  // Fit-to-container scaling for docx preview
  const fitPreview = useCallback(() => {
    const scroll = previewScrollRef.current;
    const inner = previewRef.current;
    if (!scroll || !inner) return;
    const page =
      inner.querySelector<HTMLElement>("section.docx-preview") ||
      inner.querySelector<HTMLElement>("section.docx");
    if (!page) return;
    const padding = 24;
    const availW = scroll.clientWidth - padding;
    const availH = scroll.clientHeight - padding;
    const pw = page.offsetWidth || 816;
    const ph = page.offsetHeight || 1056;
    if (!pw || !ph) return;
    const scale = Math.min(availW / pw, availH / ph, 1);
    inner.style.transformOrigin = "top center";
    inner.style.transform = `scale(${scale})`;
    inner.style.width = `${pw}px`;
    inner.style.height = `${ph}px`;
  }, []);

  useEffect(() => {
    const scroll = previewScrollRef.current;
    if (!scroll) return;
    const ro = new ResizeObserver(() => fitPreview());
    ro.observe(scroll);
    return () => ro.disconnect();
  }, [fitPreview]);

  async function doExportWord() {
    try {
      setBusy(true);
      const blob = await generate();
      saveAs(blob, `QuyetDinh_${soQD || "cong-tac"}.docx`);
    } catch (e) {
      console.error(e);
      toast.error("Lỗi khi tạo Word: " + (e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  async function doExportPdf() {
    let holder: HTMLDivElement | null = null;
    try {
      setBusy(true);
      const blob = await generate();

      holder = document.createElement("div");
      holder.style.cssText = [
        "position:fixed",
        "left:-10000px",
        "top:0",
        "visibility:visible",
        "opacity:1",
        "pointer-events:none",
        "background:#ffffff",
      ].join(";");
      document.body.appendChild(holder);

      await renderAsync(blob, holder, undefined, {
        inWrapper: true,
        className: "docx-pdf",
      });

      if ((document as unknown as { fonts?: { ready: Promise<unknown> } }).fonts?.ready) {
        await (document as unknown as { fonts: { ready: Promise<unknown> } }).fonts.ready;
      }
      await new Promise<void>((r) => requestAnimationFrame(() => r()));
      await new Promise((r) => setTimeout(r, 800));

      const pages = holder.querySelectorAll<HTMLElement>("section.docx");
      if (!pages.length) throw new Error("Không tìm thấy nội dung để xuất PDF");

      const pdf = new jsPDF({ unit: "pt", format: "a4" });
      const pageW = pdf.internal.pageSize.getWidth();
      const pageH = pdf.internal.pageSize.getHeight();

      for (let i = 0; i < pages.length; i++) {
        const el = pages[i];
        const w = el.scrollWidth || el.offsetWidth;
        const h = el.scrollHeight || el.offsetHeight;
        const canvas = await html2canvas(el, {
          scale: window.devicePixelRatio * 2,
          foreignObjectRendering: true,
          backgroundColor: "#ffffff",
          useCORS: true,
          logging: false,
          width: w,
          height: h,
          windowWidth: w,
          windowHeight: h,
        });
        const img = canvas.toDataURL("image/jpeg", 0.95);
        const ratio = Math.min(pageW / canvas.width, pageH / canvas.height);
        const iw = canvas.width * ratio;
        const ih = canvas.height * ratio;
        if (i > 0) pdf.addPage();
        pdf.addImage(img, "JPEG", (pageW - iw) / 2, 0, iw, ih);
      }
      pdf.save(`QuyetDinh_${soQD || "cong-tac"}.pdf`);
    } catch (e) {
      console.error(e);
      toast.error("Lỗi khi xuất PDF: " + (e as Error).message);
    } finally {
      if (holder && holder.parentNode) holder.parentNode.removeChild(holder);
      setBusy(false);
    }
  }

  function updatePerson(i: number, patch: Partial<Person>) {
    setPeople((prev) => prev.map((p, j) => (j === i ? { ...p, ...patch } : p)));
  }

  function pickContact(i: number, c: Contact) {
    updatePerson(i, {
      hoTen: c.hoTen,
      chucDanh: c.chucDanh,
      donVi: c.banMa,
      gioiTinh: c.gioiTinh === "Nam" ? "Ông" : "Bà",
    });
  }

  function addPerson() {
    setPeople((prev) => [...prev, { hoTen: "", gioiTinh: "Ông", chucDanh: "", donVi: "" }]);
  }
  function removePerson(i: number) {
    setPeople((prev) => (prev.length > 1 ? prev.filter((_, j) => j !== i) : prev));
  }

  async function handleImportContacts(e: React.ChangeEvent<HTMLInputElement>) {
    const f = e.target.files?.[0];
    if (!f) return;
    try {
      const buf = await f.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });

      const wsCB = wb.Sheets["CanBo"] || wb.Sheets[wb.SheetNames[0]];
      const rowsCB = XLSX.utils.sheet_to_json<Record<string, unknown>>(wsCB, { defval: "" });
      const listCB: Contact[] = rowsCB
        .map((r) => ({
          hoTen: String(r.HoTen ?? r["Họ tên"] ?? "").trim(),
          chucDanh: String(r.ChucDanh ?? r["Chức danh"] ?? "").trim(),
          banMa: String(r.BanMa ?? r["Ban"] ?? "").trim(),
          gioiTinh: String(r.GioiTinh ?? r["Giới tính"] ?? "").trim(),
        }))
        .filter((c) => c.hoTen);
      setContacts(listCB);

      const wsSep = wb.Sheets["Sep"] || wb.Sheets["Sếp"] || wb.Sheets["LanhDao"];
      let listSep: Sep[] = [];
      if (wsSep) {
        const rowsSep = XLSX.utils.sheet_to_json<Record<string, unknown>>(wsSep, { defval: "" });
        listSep = rowsSep
          .map((r) => ({
            hoTen: String(r.HoTen ?? r["Họ tên"] ?? "").trim(),
            chucDanh: String(r.ChucDanh ?? r["Chức danh"] ?? "").trim(),
            phuTrachBan: String(r.PhuTrachBan ?? r["Phụ trách"] ?? r["Ban"] ?? "").trim(),
            gioiTinh: String(r.GioiTinh ?? r["Giới tính"] ?? "").trim(),
          }))
          .filter((s) => s.hoTen);
      }
      setSeps(listSep);

      toast.success(
        `Đã nhập ${listCB.length} cán bộ` +
          (listSep.length ? ` và ${listSep.length} sếp (người ký).` : "."),
      );
    } catch (err) {
      toast.error("Lỗi khi đọc file: " + (err as Error).message);
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  }

  async function handleUploadTemplate(n: 1 | 2 | 3, e: React.ChangeEvent<HTMLInputElement>) {
    const f = e.target.files?.[0];
    if (!f) return;
    try {
      const buf = await f.arrayBuffer();
      try {
        buildDoc(buf, {});
      } catch {
        try {
          new PizZip(buf);
        } catch {
          throw new Error("File không phải .docx hợp lệ");
        }
      }
      const b64 = bufToBase64(buf);
      const next = { ...tplOverrides, [String(n)]: b64 };
      setTplOverrides(next);
      try {
        localStorage.setItem(TPL_STORE_KEY, JSON.stringify(next));
      } catch {
        toast.warning("Không lưu được vào bộ nhớ trình duyệt (file quá lớn)");
      }
      toast.success(`Đã cập nhật mẫu ${n === 1 ? "cá nhân" : n === 2 ? "nhóm" : "danh sách"}.`);
    } catch (err) {
      toast.error("Lỗi khi tải mẫu: " + (err as Error).message);
    } finally {
      e.target.value = "";
    }
  }

  function resetTemplate(n: 1 | 2 | 3) {
    const next = { ...tplOverrides };
    delete next[String(n)];
    setTplOverrides(next);
    localStorage.setItem(TPL_STORE_KEY, JSON.stringify(next));
  }

  async function handleAiExtract(e: React.ChangeEvent<HTMLInputElement>) {
    const f = e.target.files?.[0];
    if (!f) return;
    try {
      setAiBusy(true);
      toast.info("AI đang đọc giấy đề nghị...");
      const base64 = await fileToBase64(f);
      const result = await extractDeNghi({
        data: {
          fileName: f.name,
          mimeType: f.type || (f.name.endsWith(".pdf") ? "application/pdf" : "image/jpeg"),
          base64,
        },
      });
      applyAiResult(result);
      toast.success("Đã điền thông tin từ giấy đề nghị.");
    } catch (err) {
      console.error(err);
      toast.error("Lỗi trích xuất AI: " + (err as Error).message);
    } finally {
      setAiBusy(false);
      if (aiInputRef.current) aiInputRef.current.value = "";
    }
  }

  function applyAiResult(r: {
    soQD: string | null;
    banChuyenMon: string | null;
    tuNgay: string | null;
    denNgay: string | null;
    diaDiem: string | null;
    phuongTien: string | null;
    lyDo: string | null;
    nguoiKy: string | null;
    people: Array<{ hoTen: string; gioiTinh: string; chucDanh: string; donVi: string }>;
  }) {
    if (r.soQD) setSoQD(r.soQD);
    if (r.tuNgay) setTuNgay(r.tuNgay);
    if (r.denNgay) setDenNgay(r.denNgay);
    if (r.diaDiem) setDiaDiem(r.diaDiem);
    if (r.phuongTien) setPhuongTien(r.phuongTien);
    if (r.lyDo) setLyDo(r.lyDo);
    if (r.nguoiKy) setNguoiKy(r.nguoiKy);
    if (r.banChuyenMon) {
      const bcm = r.banChuyenMon.toLowerCase();
      const idx = BAN_OPTIONS.findIndex(
        (b) =>
          b.full.toLowerCase() === bcm ||
          bcm.includes(b.abbr.toLowerCase()) ||
          bcm.includes(b.full.toLowerCase()),
      );
      if (idx >= 0) setBanIdx(String(idx));
    }
    if (r.people?.length) {
      const mapped: Person[] = r.people.map((p) => ({
        hoTen: p.hoTen,
        gioiTinh: p.gioiTinh === "Bà" ? "Bà" : "Ông",
        chucDanh: p.chucDanh,
        donVi: p.donVi,
      }));
      setPeople(mapped);
      setNguoiBaoCaoIdx("0");
    }
  }

  const nguoiKySuggestions = useMemo(() => {
    const banMa = ban?.abbr || "";
    const withMatch = seps.map((s) => {
      const bans = s.phuTrachBan
        .split(/[,;/]/)
        .map((x) => x.trim())
        .filter(Boolean);
      const match = bans.includes(banMa);
      return { s, match };
    });
    withMatch.sort((a, b) => Number(b.match) - Number(a.match));
    return withMatch;
  }, [seps, ban]);

  const templateLabel =
    templateN === 1 ? "Cá nhân" : templateN === 2 ? "Nhóm (2-4)" : "Danh sách đính kèm";

  const tplUploaded = (n: 1 | 2 | 3) => !!tplOverrides[String(n)];

  return (
    <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-start">
      {/* LEFT: form */}
      <div className="space-y-4 lg:max-h-[calc(100vh-6rem)] lg:overflow-y-auto lg:pr-2">
        {/* AI extract */}
        <Card className="p-4 space-y-2 border-primary/40 bg-primary/5">
          <div className="flex items-center gap-2 text-sm font-medium">
            <Sparkles className="h-4 w-4 text-primary" />
            Đọc giấy đề nghị bằng AI
          </div>
          <p className="text-xs text-muted-foreground">
            Tải lên giấy đề nghị đi công tác (PDF hoặc ảnh). AI sẽ tự động trích xuất và điền vào form.
          </p>
          <Button
            onClick={() => aiInputRef.current?.click()}
            disabled={aiBusy}
            className="w-full"
          >
            {aiBusy ? (
              <>
                <Loader2 className="h-4 w-4 mr-2 animate-spin" /> Đang đọc...
              </>
            ) : (
              <>
                <Sparkles className="h-4 w-4 mr-2" /> Chọn file PDF / ảnh
              </>
            )}
          </Button>
          <input
            ref={aiInputRef}
            type="file"
            accept="application/pdf,image/*"
            className="hidden"
            onChange={handleAiExtract}
          />
        </Card>

        {/* Toolbar - compact */}
        <Card className="px-3 py-2">
          <div className="flex flex-wrap items-center gap-2">
            <span className="text-xs font-medium text-muted-foreground mr-1">
              Danh bạ &amp; Form mẫu:
            </span>
            <Button
              variant="outline"
              size="sm"
              className="h-8"
              onClick={() => fileInputRef.current?.click()}
            >
              <Upload className="h-3.5 w-3.5 mr-1.5" />
              Nhập danh bạ
              {contacts.length > 0 && (
                <span className="ml-1 text-xs text-muted-foreground">
                  ({contacts.length}
                  {seps.length ? `+${seps.length}` : ""})
                </span>
              )}
            </Button>
            <DropdownMenu>
              <DropdownMenuTrigger asChild>
                <Button variant="outline" size="sm" className="h-8">
                  <MoreHorizontal className="h-3.5 w-3.5 mr-1.5" />
                  File mẫu
                </Button>
              </DropdownMenuTrigger>
              <DropdownMenuContent align="start" className="w-64">
                <DropdownMenuLabel>Tải xuống mẫu</DropdownMenuLabel>
                <DropdownMenuItem
                  onClick={() =>
                    downloadFromUrl("/samples/danh_ba_mau.xlsx", "danh_ba_mau.xlsx")
                  }
                >
                  <Download className="h-3.5 w-3.5 mr-2" /> File mẫu danh bạ (.xlsx)
                </DropdownMenuItem>
                <DropdownMenuItem
                  onClick={() =>
                    downloadFromUrl("/samples/mau_ca_nhan.docx", "Mau_QD_ca_nhan.docx")
                  }
                >
                  <Download className="h-3.5 w-3.5 mr-2" /> Mẫu Cá nhân
                </DropdownMenuItem>
                <DropdownMenuItem
                  onClick={() =>
                    downloadFromUrl("/samples/mau_nhom.docx", "Mau_QD_nhom.docx")
                  }
                >
                  <Download className="h-3.5 w-3.5 mr-2" /> Mẫu Nhóm (2-4)
                </DropdownMenuItem>
                <DropdownMenuItem
                  onClick={() =>
                    downloadFromUrl(
                      "/samples/mau_danh_sach.docx",
                      "Mau_QD_danh_sach.docx",
                    )
                  }
                >
                  <Download className="h-3.5 w-3.5 mr-2" /> Mẫu Danh sách (≥5)
                </DropdownMenuItem>
                <DropdownMenuSeparator />
                <DropdownMenuLabel>Thay mẫu Word đang dùng</DropdownMenuLabel>
                <DropdownMenuItem onClick={() => tplInput1.current?.click()}>
                  <Upload className="h-3.5 w-3.5 mr-2" /> Thay mẫu Cá nhân
                  {tplUploaded(1) && <span className="ml-auto text-xs text-green-600">✓</span>}
                </DropdownMenuItem>
                <DropdownMenuItem onClick={() => tplInput2.current?.click()}>
                  <Upload className="h-3.5 w-3.5 mr-2" /> Thay mẫu Nhóm
                  {tplUploaded(2) && <span className="ml-auto text-xs text-green-600">✓</span>}
                </DropdownMenuItem>
                <DropdownMenuItem onClick={() => tplInput3.current?.click()}>
                  <Upload className="h-3.5 w-3.5 mr-2" /> Thay mẫu Danh sách
                  {tplUploaded(3) && <span className="ml-auto text-xs text-green-600">✓</span>}
                </DropdownMenuItem>
                {(tplUploaded(1) || tplUploaded(2) || tplUploaded(3)) && (
                  <>
                    <DropdownMenuSeparator />
                    {tplUploaded(1) && (
                      <DropdownMenuItem onClick={() => resetTemplate(1)}>
                        Khôi phục mẫu Cá nhân gốc
                      </DropdownMenuItem>
                    )}
                    {tplUploaded(2) && (
                      <DropdownMenuItem onClick={() => resetTemplate(2)}>
                        Khôi phục mẫu Nhóm gốc
                      </DropdownMenuItem>
                    )}
                    {tplUploaded(3) && (
                      <DropdownMenuItem onClick={() => resetTemplate(3)}>
                        Khôi phục mẫu Danh sách gốc
                      </DropdownMenuItem>
                    )}
                  </>
                )}
              </DropdownMenuContent>
            </DropdownMenu>
            <span className="ml-auto text-xs text-muted-foreground">
              Đang dùng: mẫu {templateN}
            </span>
          </div>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls"
            className="hidden"
            onChange={handleImportContacts}
          />
          <input
            ref={tplInput1}
            type="file"
            accept=".docx"
            className="hidden"
            onChange={(e) => handleUploadTemplate(1, e)}
          />
          <input
            ref={tplInput2}
            type="file"
            accept=".docx"
            className="hidden"
            onChange={(e) => handleUploadTemplate(2, e)}
          />
          <input
            ref={tplInput3}
            type="file"
            accept=".docx"
            className="hidden"
            onChange={(e) => handleUploadTemplate(3, e)}
          />
        </Card>

        <Card className="p-5 space-y-4">
          <h2 className="text-lg font-semibold">Giao diện nhập liệu</h2>

          <div className="grid grid-cols-2 gap-3">
            <div className="space-y-1.5">
              <Label className="text-xs">Số quyết định</Label>
              <Input
                value={soQD}
                onChange={(e) => setSoQD(e.target.value)}
                onFocus={(e) => {
                  if (soQD === DEFAULT_SO_QD) {
                    setSoQD("");
                    e.currentTarget.value = "";
                  } else {
                    e.currentTarget.select();
                  }
                }}
                onBlur={() => {
                  if (!soQD.trim()) setSoQD(DEFAULT_SO_QD);
                }}
                placeholder="___/QĐ-KVN"
                className="font-mono"
              />
            </div>
            <div className="space-y-1.5">
              <Label className="text-xs">Ban chuyên môn (đề xuất)</Label>
              <Select value={banIdx} onValueChange={setBanIdx}>
                <SelectTrigger>
                  <SelectValue placeholder="Chọn ban" />
                </SelectTrigger>
                <SelectContent>
                  {BAN_OPTIONS.map((b, i) => (
                    <SelectItem key={i} value={String(i)}>
                      {b.full}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>
            </div>

            <div className="space-y-1.5">
              <Label className="text-xs">Từ ngày</Label>
              <Input type="date" value={tuNgay} onChange={(e) => setTuNgay(e.target.value)} />
            </div>
            <div className="space-y-1.5">
              <Label className="text-xs">Đến ngày</Label>
              <Input type="date" value={denNgay} onChange={(e) => setDenNgay(e.target.value)} />
            </div>
          </div>

          <div className="space-y-1.5">
            <Label className="text-xs">Đi công tác tại</Label>
            <Input value={diaDiem} onChange={(e) => setDiaDiem(e.target.value)} placeholder="Hà Nội" />
          </div>

          <div className="space-y-1.5">
            <Label className="text-xs">
              Lý do công tác{" "}
              <span className="text-muted-foreground font-normal">
                (mỗi dòng = một gạch đầu dòng của Điều 2)
              </span>
            </Label>
            <Textarea
              rows={4}
              value={lyDo}
              onChange={(e) => setLyDo(e.target.value)}
              placeholder={`Làm việc với đối tác về hợp đồng cung cấp khí\nKhảo sát tuyến ống dẫn khí\nHọp báo cáo tiến độ dự án`}
            />
          </div>

          <div className="space-y-1.5">
            <Label className="text-xs">Phương tiện</Label>
            <Input
              value={phuongTien}
              onChange={(e) => setPhuongTien(e.target.value)}
              placeholder="Máy bay, ô tô"
            />
          </div>

          <div className="border-t pt-4 space-y-3">
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-2 font-medium text-sm">
                <Users className="h-4 w-4" />
                Danh sách cán bộ
                <span className="text-xs text-muted-foreground">
                  ({people.length} người → mẫu {templateN})
                </span>
              </div>
              <Button variant="outline" size="sm" onClick={addPerson}>
                <Plus className="h-3.5 w-3.5 mr-1" /> Thêm người
              </Button>
            </div>

            <datalist id="contacts-datalist">
              {contacts.map((c, i) => (
                <option key={i} value={c.hoTen}>
                  {c.chucDanh} - {c.banMa}
                </option>
              ))}
            </datalist>

            <div className="space-y-2">
              <div className="grid grid-cols-12 gap-2 text-xs text-muted-foreground px-1">
                <div className="col-span-2">GT</div>
                <div className="col-span-4">Họ tên</div>
                <div className="col-span-3">Chức danh</div>
                <div className="col-span-2">Đơn vị</div>
                <div className="col-span-1"></div>
              </div>
              {people.map((p, i) => (
                <div key={i} className="grid grid-cols-12 gap-2 items-center">
                  <div className="col-span-2">
                    <Select
                      value={p.gioiTinh}
                      onValueChange={(v) => updatePerson(i, { gioiTinh: v as "Ông" | "Bà" })}
                    >
                      <SelectTrigger>
                        <SelectValue />
                      </SelectTrigger>
                      <SelectContent>
                        <SelectItem value="Ông">Ông</SelectItem>
                        <SelectItem value="Bà">Bà</SelectItem>
                      </SelectContent>
                    </Select>
                  </div>
                  <div className="col-span-4">
                    <Input
                      list="contacts-datalist"
                      value={p.hoTen}
                      onChange={(e) => {
                        const v = e.target.value;
                        const c = contacts.find((x) => x.hoTen === v);
                        if (c) pickContact(i, c);
                        else updatePerson(i, { hoTen: v });
                      }}
                      placeholder="Nguyễn Văn A"
                    />
                  </div>
                  <div className="col-span-3">
                    <Input
                      value={p.chucDanh}
                      onChange={(e) => updatePerson(i, { chucDanh: e.target.value })}
                      placeholder="Chức danh"
                      list={`chuc-danh-${i}`}
                    />
                    <datalist id={`chuc-danh-${i}`}>
                      {CHUC_DANH_OPTIONS.map((c) => (
                        <option key={c} value={c} />
                      ))}
                    </datalist>
                  </div>
                  <div className="col-span-2">
                    <Input
                      value={p.donVi}
                      onChange={(e) => updatePerson(i, { donVi: e.target.value })}
                      placeholder="TMPC"
                    />
                  </div>
                  <div className="col-span-1 flex justify-end">
                    <Button
                      variant="ghost"
                      size="icon"
                      disabled={people.length === 1}
                      onClick={() => removePerson(i)}
                    >
                      <Trash2 className="h-4 w-4" />
                    </Button>
                  </div>
                </div>
              ))}
            </div>

            <div className="space-y-1.5">
              <Label className="text-xs">Người báo cáo sau công tác (mặc định là người đầu tiên)</Label>
              <Select value={nguoiBaoCaoIdx} onValueChange={setNguoiBaoCaoIdx}>
                <SelectTrigger>
                  <SelectValue placeholder="Chọn" />
                </SelectTrigger>
                <SelectContent>
                  {people.map((p, i) => (
                    <SelectItem key={i} value={String(i)}>
                      #{i + 1} {p.hoTen || `(chưa nhập tên)`}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>
            </div>

            <div className="space-y-1.5">
              <Label className="text-xs">
                Người ký{" "}
                {seps.length > 0 && ban && (
                  <span className="text-muted-foreground">
                    (ưu tiên sếp phụ trách {ban.abbr})
                  </span>
                )}
              </Label>
              {seps.length > 0 ? (
                <div className="flex gap-2">
                  <Select
                    value=""
                    onValueChange={(v) => {
                      const s = seps.find((x) => x.hoTen === v);
                      if (s) setNguoiKy(s.hoTen);
                    }}
                  >
                    <SelectTrigger className="flex-1">
                      <SelectValue placeholder="Chọn sếp từ danh bạ" />
                    </SelectTrigger>
                    <SelectContent>
                      {nguoiKySuggestions.map(({ s, match }, i) => (
                        <SelectItem key={i} value={s.hoTen}>
                          {match && "⭐ "}
                          {s.hoTen} — {s.chucDanh}
                          {s.phuTrachBan && ` (${s.phuTrachBan})`}
                        </SelectItem>
                      ))}
                    </SelectContent>
                  </Select>
                  <Input
                    className="flex-1"
                    value={nguoiKy}
                    onChange={(e) => setNguoiKy(e.target.value)}
                    placeholder="Hoặc nhập tay"
                  />
                </div>
              ) : (
                <Input
                  value={nguoiKy}
                  onChange={(e) => setNguoiKy(e.target.value)}
                  placeholder="Họ tên người ký"
                />
              )}
            </div>
          </div>
        </Card>

        <div className="grid grid-cols-2 gap-2">
          <Button variant="secondary" onClick={saveToHistory} className="h-10">
            <Save className="h-4 w-4 mr-2" /> Lưu
          </Button>
          <DropdownMenu>
            <DropdownMenuTrigger asChild>
              <Button variant="secondary" className="h-10">
                <History className="h-4 w-4 mr-2" /> Lịch sử
                {history.length > 0 && (
                  <span className="ml-1 text-xs text-muted-foreground">
                    ({history.length})
                  </span>
                )}
              </Button>
            </DropdownMenuTrigger>
            <DropdownMenuContent align="end" className="w-[420px]">
              <DropdownMenuLabel>10 quyết định gần nhất</DropdownMenuLabel>
              {history.length === 0 ? (
                <div className="px-2 py-3 text-xs text-muted-foreground">
                  Chưa có quyết định nào được lưu.
                </div>
              ) : (
                history.map((h) => (
                  <DropdownMenuItem
                    key={h.id}
                    onSelect={(e) => {
                      e.preventDefault();
                      loadFromHistory(h.id);
                    }}
                    className="flex items-start gap-2"
                  >
                    <div className="flex-1 min-w-0">
                      <div className="text-sm truncate">{h.label}</div>
                      <div className="text-[10px] text-muted-foreground">
                        {new Date(h.savedAt).toLocaleString("vi-VN")}
                      </div>
                    </div>
                    <button
                      type="button"
                      className="text-muted-foreground hover:text-destructive p-1"
                      onClick={(e) => {
                        e.stopPropagation();
                        e.preventDefault();
                        deleteHistoryItem(h.id);
                      }}
                      aria-label="Xóa"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </DropdownMenuItem>
                ))
              )}
            </DropdownMenuContent>
          </DropdownMenu>
        </div>
        <div className="grid grid-cols-2 gap-3">
          <Button variant="outline" onClick={doExportWord} disabled={busy} className="h-11">
            <FileText className="h-4 w-4 mr-2" /> Xuất Word
          </Button>
          <Button
            onClick={doExportPdf}
            disabled={busy}
            className="h-11 bg-green-600 hover:bg-green-700 text-white"
          >
            <FileDown className="h-4 w-4 mr-2" /> Xuất PDF
          </Button>
        </div>
      </div>

      {/* RIGHT: preview */}
      <div className="space-y-3 lg:sticky lg:top-4 lg:self-start">
        <Card className="p-3">
          <div className="flex items-center justify-between mb-2">
            <div>
              <h2 className="text-base font-semibold">Xem trước (realtime)</h2>
              <div className="text-xs text-muted-foreground">
                Mẫu: {templateLabel} • tự cập nhật khi nhập
              </div>
            </div>
          </div>
          <div
            ref={previewScrollRef}
            className="bg-muted/30 rounded-md border overflow-hidden flex justify-center items-start p-4 qd-preview-scope"
            style={{ height: "calc(100vh - 8rem)" }}
          >
            <div ref={previewRef} className="bg-white shadow-sm" />
          </div>
        </Card>
      </div>
    </div>
  );
}

export default QuyetDinhTool;
