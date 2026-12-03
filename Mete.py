# -*- coding: utf-8 -*-
"""
Mete Bilgi Notu Hazırlayıcı
Yerel Windows masaüstü uygulaması. Dosyalar dışarı gönderilmez.
"""
import os, re, json, sys, traceback
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import fitz
except Exception:
    fitz = None
try:
    from docx import Document
    from docx.shared import Pt
except Exception:
    Document = None

APP_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
USER_DIR = Path(os.getenv("LOCALAPPDATA", str(Path.home()))) / "MeteBilgiNotu"
USER_DIR.mkdir(parents=True, exist_ok=True)
CONFIG_PATH = USER_DIR / "ayarlar.json"
TEMPLATE_PATH = APP_DIR / "Mete_Sablon.docx"

DEFAULT_OFFENSES = [
    "Türk Milletini, Devletin Kurum ve Kuruluşlarını Aşağılama (TCK 301)",
    "Diğer / kendim yazacağım"
]

def load_config():
    try:
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {"sicil": "546319", "imza_ad": "", "imza_gorev": "", "offenses": DEFAULT_OFFENSES}

def save_config(cfg):
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")

def read_file(path):
    ext = Path(path).suffix.lower()
    if ext == ".pdf":
        if fitz is None:
            raise RuntimeError("PDF okuyucu bileşeni yüklü değil.")
        d = fitz.open(path)
        return "\n".join(p.get_text("text") for p in d)
    if ext == ".docx":
        if Document is None:
            raise RuntimeError("Word okuyucu bileşeni yüklü değil.")
        d = Document(path)
        parts = [p.text for p in d.paragraphs]
        for t in d.tables:
            for row in t.rows:
                parts.extend(c.text for c in row.cells)
        return "\n".join(parts)
    raise ValueError("Yalnızca PDF ve DOCX dosyaları desteklenir.")

def clean(s):
    return re.sub(r"\s+", " ", s or "").strip(" \t\r\n:;")

def first(patterns, text, flags=re.I|re.S):
    for pat in patterns:
        m = re.search(pat, text, flags)
        if m:
            return clean(m.group(1))
    return ""

def extract_fields(text, filename):
    # Account identity
    account = re.search(r'"([^"\n]{2,100}?)\s+@([A-Za-z0-9_.-]{2,60})\s+ID\s*:\s*(\d{5,30})', text, re.I)
    if not account:
        account = re.search(r'([A-ZÇĞİÖŞÜa-zçğıöşü .-]{3,70})\s+@([A-Za-z0-9_.-]{2,60})\s+ID\s*:\s*(\d{5,30})', text, re.I)
    display = clean(account.group(1)) if account else ""
    username = clean(account.group(2)) if account else ""

    report_no = first([r'RAPOR NO\s*:\s*([A-Z0-9-]+)'], text)
    subject = first([r'KONU\s*:\s*([^\n]+)'], text)

    tckn = first([r'TCKN\s*:\s*(\d{11})', r'Vatandaşlık No\s*:?\s*(\d{11})'], text)
    person = first([r'Adı Soyadı\s*:?\s*([A-ZÇĞİÖŞÜa-zçğıöşü .-]{3,80})',
                    r'Kim Hakkında\s*:\s*\(([^()\n]+?)\s*-\s*TCKN'], text)
    # Prefer the named subject field over account display name.
    person = clean(person)
    email = first([r'E-Posta Adresi\s*:?\s*([^\s]+@[^\s]+)'], text)
    phone = first([r'Telefon Numarası 1\s*:?\s*([0-9+() -]{10,20})'], text)

    # Address can appear in prose or in a labeled field. Never infer it.
    address = first([
        r'son mernis adresinin\s*[“"]([^”"\n]{8,250})[”"]',
        r'Mernis Adresi(?:/Tarihi)?\s*:?\s*([^\n]{10,250})'
    ], text)
    if address and re.search(r'Taşınma|Tescil', address, re.I) and not re.search(r'Mah|Sok|Cad|Sk|No', address, re.I):
        address = ""

    return {
        "filename": Path(filename).name,
        "report_no": report_no, "subject": subject, "display": display,
        "username": username, "person": person,
        "tckn": tckn, "address": address, "email": email, "phone": phone,
        "text": text
    }

def replace_para(p, text, bold_parts=()):
    p.clear()
    # Make text readable and preserve the template's paragraph style.
    remaining = text
    while remaining:
        matches = [(remaining.find(x), x) for x in bold_parts if x and remaining.find(x) >= 0]
        if not matches:
            p.add_run(remaining)
            break
        pos, token = min(matches, key=lambda x: x[0])
        if pos:
            p.add_run(remaining[:pos])
        r = p.add_run(token)
        r.bold = True
        remaining = remaining[pos+len(token):]

def make_docx(item, outpath, cfg, offense):
    if Document is None:
        raise RuntimeError("Word bileşeni yüklü değil.")
    if not TEMPLATE_PATH.exists():
        raise RuntimeError("Mete_Sablon.docx bulunamadı. Program klasöründeki şablonu kontrol edin.")
    d = Document(str(TEMPLATE_PATH))
    display = item["display"] or "[GÖRÜNEN İSİM - KONTROL]"
    username = item["username"] or "[KULLANICI ADI - KONTROL]"
    person = item["person"] or "[ŞAHIS ADI SOYADI - KONTROL]"
    tckn = item["tckn"] or ""
    address = item["address"] or "[MERNİS ADRESİ - RAPORDA BULUNAMADI / KONTROL]"
    number = item.get("admin_no","[İDARİ NO]")
    sicil = cfg.get("sicil","")
    crime = offense or "[SUÇ UNSURU SEÇİLMEDİ]"

    # Top heading line
    p = d.paragraphs[2]
    p.clear()
    r=p.add_run("Sayı : "); r.bold=True
    r=p.add_run(number); r.bold=True
    p.add_run("\n")
    r=p.add_run("Konu : "); r.bold=True
    r=p.add_run("@"+username+" isimli/rumuzlu hesap hk."); r.bold=True

    first_para = (f"Siber Suçlarla Mücadele Şube Müdürlüğü Önleme Büro Amirliği’nde {sicil} "
        f"sicil sayılı polis memuru olarak; internet üzerinde herkese açık kaynaklarda yürütülen "
        f"sanal devriye faaliyetleri esnasında; \"{display} @{username}\" isimli/rumuzlu "
        f"sosyal medya kullanıcısının {crime} olabileceği değerlendirilen paylaşımları görülmüştür.")
    replace_para(d.paragraphs[7], first_para,
                 [f"{display} @{username}", crime])

    tc_part = f" (TC: {tckn})" if tckn else " (TC: [RAPORDA BULUNAMADI])"
    second_para = (f"\"{display} @{username}\" isimli/rumuzlu sosyal medya kullanıcısının "
        f"kullanıcı hesabının kimlik ve adres tespitine yönelik yapılan araştırmalar "
        f"“{person}{tc_part}” isimli şahsın kullanımında olabileceği değerlendirilmiştir. "
        f"Şahsın son mernis adresinin “{address}” bilgilerine ulaşılmıştır.")
    replace_para(d.paragraphs[9], second_para,
                 [f"{display} @{username}", person, tckn, address])

    # Editable signature fields in settings; leave placeholders if not configured.
    if d.tables:
        d.tables[0].rows[0].cells[0].text = cfg.get("imza_ad") or "[AD SOYAD]"
        d.tables[0].rows[1].cells[0].text = cfg.get("imza_gorev") or "[GÖREV]"
        d.tables[0].rows[2].cells[0].text = "Polis Memuru"
    for sec in d.sections:
        for p in sec.footer.paragraphs:
            if "[SİCİL NO]" in p.text:
                for run in p.runs:
                    run.text = run.text.replace("[SİCİL NO]", sicil or "[SİCİL NO]")
    d.save(outpath)

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Mete - Otomatik Bilgi Notu Hazırlayıcı")
        self.geometry("1120x760")
        self.minsize(960,650)
        self.configure(bg="#f3f5f8")
        self.cfg = load_config()
        self.items = []
        self.current = None
        self._build()

    def _build(self):
        style=ttk.Style(self)
        try: style.theme_use("clam")
        except: pass
        style.configure("Treeview", rowheight=28, font=("Segoe UI",9))
        style.configure("Treeview.Heading", font=("Segoe UI",9,"bold"))
        header=tk.Frame(self,bg="#16263d",height=76); header.pack(fill="x")
        tk.Label(header,text="METE",font=("Segoe UI",21,"bold"),fg="white",bg="#16263d").pack(side="left",padx=(22,8),pady=16)
        tk.Label(header,text="Otomatik Bilgi Notu Hazırlayıcı",font=("Segoe UI",12),fg="#dce6f2",bg="#16263d").pack(side="left",pady=22)
        tk.Button(header,text="Ayarlar",command=self.settings,bg="#304967",fg="white",relief="flat",padx=18,pady=8).pack(side="right",padx=20,pady=18)

        top=tk.Frame(self,bg="#f3f5f8"); top.pack(fill="x",padx=18,pady=(14,8))
        tk.Button(top,text="＋  Rapor Ekle (PDF / Word)",command=self.add_files,bg="#1769aa",fg="white",font=("Segoe UI",10,"bold"),relief="flat",padx=15,pady=10).pack(side="left")
        tk.Button(top,text="Seçiliyi Kaldır",command=self.remove_selected,relief="flat",padx=14,pady=10).pack(side="left",padx=8)
        tk.Label(top,text="Birden fazla rapor ekleyebilir, her raporu ayrı ayrı düzenleyebilirsin.",bg="#f3f5f8",fg="#58677a",font=("Segoe UI",9)).pack(side="left",padx=10)

        body=tk.PanedWindow(self,orient="horizontal",sashwidth=7,bg="#d5dce5",bd=0)
        body.pack(fill="both",expand=True,padx=18,pady=8)
        left=tk.Frame(body,bg="white",padx=10,pady=10); right=tk.Frame(body,bg="white",padx=14,pady=12)
        body.add(left,width=330); body.add(right)
        tk.Label(left,text="YÜKLENEN RAPORLAR",bg="white",fg="#25364a",font=("Segoe UI",10,"bold")).pack(anchor="w",pady=(0,8))
        self.tree=ttk.Treeview(left,columns=("state",),show="tree headings",selectmode="browse")
        self.tree.heading("#0",text="Dosya"); self.tree.heading("state",text="Durum")
        self.tree.column("#0",width=235); self.tree.column("state",width=70)
        self.tree.pack(fill="both",expand=True)
        self.tree.bind("<<TreeviewSelect>>",self.select_item)
        tk.Label(left,text="Dosyalar bilgisayarında işlenir; dış servise yüklenmez.",bg="white",fg="#16804a",font=("Segoe UI",8),wraplength=280).pack(anchor="w",pady=(10,0))

        tk.Label(right,text="BİLGİ NOTU ALANLARI",bg="white",fg="#25364a",font=("Segoe UI",10,"bold")).grid(row=0,column=0,columnspan=4,sticky="w",pady=(0,10))
        self.vars={}
        fields=[
            ("admin_no","Sayı / İdari No",True),
            ("display","Görünen isim",True),("username","Kullanıcı adı",True),
            ("person","Şahıs adı soyadı",True),
            ("tckn","T.C. kimlik no",True),("address","MERNİS adresi",True),
        ]
        for idx,(key,label,editable) in enumerate(fields,1):
            row=(idx-1)//2+1; col=((idx-1)%2)*2
            tk.Label(right,text=label,bg="white",fg="#4c5c70",font=("Segoe UI",9)).grid(row=row*2-1,column=col,sticky="w",padx=(0,8),pady=(4,1))
            var=tk.StringVar()
            ent=ttk.Entry(right,textvariable=var)
            ent.grid(row=row*2,column=col,columnspan=2,sticky="ew",padx=(0,14),pady=(0,4),ipady=4)
            self.vars[key]=var
        row=10
        tk.Label(right,text="Suç unsuru (ilk paragraf)",bg="white",fg="#4c5c70",font=("Segoe UI",9)).grid(row=row,column=0,sticky="w",pady=(8,2))
        self.offense_var=tk.StringVar()
        self.offense_combo=ttk.Combobox(right,textvariable=self.offense_var,values=self.cfg.get("offenses",DEFAULT_OFFENSES),state="normal")
        self.offense_combo.grid(row=row+1,column=0,columnspan=4,sticky="ew",pady=(0,8),ipady=4)
        tk.Label(right,text="Kaynak raporun özeti / kontrol",bg="white",fg="#4c5c70",font=("Segoe UI",9)).grid(row=row+2,column=0,sticky="w",pady=(3,2))
        self.preview=tk.Text(right,height=9,wrap="word",font=("Segoe UI",9),bg="#f7f9fb",relief="flat",padx=8,pady=8)
        self.preview.grid(row=row+3,column=0,columnspan=4,sticky="nsew")
        right.grid_columnconfigure(1,weight=1); right.grid_columnconfigure(3,weight=1); right.grid_rowconfigure(row+3,weight=1)

        bottom=tk.Frame(self,bg="#f3f5f8"); bottom.pack(fill="x",padx=18,pady=(4,16))
        tk.Label(bottom,text="Eksik alanları tamamla ve her raporu kontrol ettikten sonra oluştur.",bg="#f3f5f8",fg="#58677a").pack(side="left")
        tk.Button(bottom,text="Bilgi Notlarını Oluştur",command=self.generate,bg="#17834b",fg="white",font=("Segoe UI",10,"bold"),relief="flat",padx=22,pady=11).pack(side="right")

    def add_files(self):
        paths=filedialog.askopenfilenames(title="Araştırma raporlarını seç",filetypes=[("Desteklenen belgeler","*.pdf *.docx"),("PDF","*.pdf"),("Word","*.docx")])
        for path in paths:
            if any(x["path"]==path for x in self.items): continue
            try:
                text=read_file(path)
                data=extract_fields(text,path)
                data.update({"path":path,"admin_no":"","offense":""})
                self.items.append(data)
                iid=str(len(self.items)-1)
                self.tree.insert("","end",iid=iid,text=data["filename"],values=("Kontrol",))
            except Exception as e:
                messagebox.showerror("Dosya okunamadı",f"{Path(path).name}\n\n{e}")
        if self.items and not self.tree.selection():
            first_id=self.tree.get_children()[0]; self.tree.selection_set(first_id); self.select_item()

    def selected_index(self):
        sel=self.tree.selection()
        return int(sel[0]) if sel else None

    def select_item(self,event=None):
        idx=self.selected_index()
        if idx is None or idx>=len(self.items): return
        self.save_current()
        self.current=idx
        item=self.items[idx]
        for k in self.vars:
            self.vars[k].set(item.get(k,""))
        self.offense_var.set(item.get("offense",""))
        self.preview.delete("1.0","end")
        summary=(f"Dosya: {item['filename']}\nRapor no: {item.get('report_no') or 'Bulunamadı'}\n"
                 f"Konu: {item.get('subject') or 'Bulunamadı'}\n"
                 f"E-posta (kaynakta varsa): {item.get('email') or 'Bulunamadı'}\n"
                 f"Telefon (kaynakta varsa): {item.get('phone') or 'Bulunamadı'}\n\n"
                 "Not: Otomatik çıkarılan alanları kaynak raporla karşılaştır. Özellikle isim, kullanıcı adı, T.C. ve adres alanlarını onayla. Kullanıcı ID ve araştırma tarihi bilgi notuna eklenmez.")
        self.preview.insert("1.0",summary)

    def save_current(self):
        if self.current is None: return
        item=self.items[self.current]
        for k,v in self.vars.items(): item[k]=v.get().strip()
        item["offense"]=self.offense_var.get().strip()

    def remove_selected(self):
        idx=self.selected_index()
        if idx is None: return
        self.items.pop(idx)
        for iid in self.tree.get_children(): self.tree.delete(iid)
        for i,item in enumerate(self.items):
            self.tree.insert("","end",iid=str(i),text=item["filename"],values=("Kontrol",))
        self.current=None
        for v in self.vars.values(): v.set("")
        self.preview.delete("1.0","end")

    def settings(self):
        win=tk.Toplevel(self); win.title("Program Ayarları"); win.geometry("520x500"); win.transient(self); win.grab_set()
        tk.Label(win,text="Sicil numarası",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=16,pady=(16,3))
        sicil=tk.StringVar(value=self.cfg.get("sicil",""))
        ttk.Entry(win,textvariable=sicil).pack(fill="x",padx=16)
        tk.Label(win,text="İmza adı soyadı",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=16,pady=(12,3))
        ad=tk.StringVar(value=self.cfg.get("imza_ad","")); ttk.Entry(win,textvariable=ad).pack(fill="x",padx=16)
        tk.Label(win,text="Görev / unvan",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=16,pady=(12,3))
        gorev=tk.StringVar(value=self.cfg.get("imza_gorev","")); ttk.Entry(win,textvariable=gorev).pack(fill="x",padx=16)
        tk.Label(win,text="Suç unsuru seçenekleri (her satıra bir seçenek)",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=16,pady=(12,3))
        box=tk.Text(win,height=12,wrap="word"); box.pack(fill="both",expand=True,padx=16)
        box.insert("1.0","\n".join(self.cfg.get("offenses",DEFAULT_OFFENSES)))
        def save():
            self.cfg={"sicil":sicil.get().strip(),"imza_ad":ad.get().strip(),"imza_gorev":gorev.get().strip(),
                      "offenses":[x.strip() for x in box.get("1.0","end").splitlines() if x.strip()]}
            save_config(self.cfg)
            self.offense_combo["values"]=self.cfg["offenses"]
            win.destroy()
            messagebox.showinfo("Ayarlar","Ayarların kaydedildi.")
        tk.Button(win,text="Kaydet",command=save,bg="#1769aa",fg="white",relief="flat",padx=20,pady=8).pack(pady=14)

    def generate(self):
        self.save_current()
        if not self.items:
            messagebox.showwarning("Rapor yok","Önce en az bir rapor ekle."); return
        outdir=filedialog.askdirectory(title="Bilgi notlarının kaydedileceği klasörü seç")
        if not outdir: return
        created=[]; errors=[]
        for item in self.items:
            if not item.get("admin_no"):
                errors.append(f"{item['filename']}: Sayı / İdari No girilmedi."); continue
            if not item.get("offense"):
                errors.append(f"{item['filename']}: Suç unsuru seçilmedi."); continue
            safe=re.sub(r'[^\w.-]+','_',Path(item["filename"]).stem,flags=re.UNICODE)[:70]
            out=Path(outdir)/f"Mete_Bilgi_Notu_{safe}.docx"
            try:
                make_docx(item,str(out),self.cfg,item["offense"])
                created.append(str(out))
            except Exception as e:
                errors.append(f"{item['filename']}: {e}")
        msg=""
        if created: msg+=f"{len(created)} bilgi notu oluşturuldu.\nKlasör: {outdir}\n"
        if errors: msg+="\nTamamlanamayanlar:\n"+"\n".join(errors)
        if created:
            messagebox.showinfo("İşlem tamamlandı",msg)
            try: os.startfile(outdir)
            except: pass
        else:
            messagebox.showwarning("Eksik bilgi",msg)

if __name__ == "__main__":
    try:
        App().mainloop()
    except Exception:
        messagebox.showerror("Program hatası",traceback.format_exc())
