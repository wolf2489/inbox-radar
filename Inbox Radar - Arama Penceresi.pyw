# Inbox Radar - Arama Penceresi
#
# Dinleyici'nin doldurdugu veritabaninda (Cikti\Inbox Radar - Mailler.db)
# anlik arama yapar.
#
# Arama:  bosluk = VE        -> rapor fatura           : ikisi de gecen mailler
#         virgul = VEYA      -> rapor, report           : biri gecen mailler
#         "tam ifade"        -> ifade aynen gecen mailler (tirnak icindeki virgul de aranir)
#         -kelime            -> bu kelime gecmeyen mailler
#         Filtre kutulari (Kimden, Kime/CC, Konu) da ayni kurallarla calisir.
#         Posta kutulari: coklu secim; Goster = aramada listelensin, Takip et = dinleyici okusun
#         ★ = bana ozel (Kime'de ben, az kisi, kurum/sistem degil)  @ = mailde adim geciyor  ⚑ = aksiyon listesinde
#         Sol agac: Tum mailler, Bana ozel, Cevap bekleyen/gelmeyen, Aksiyonlar, Notlu, Etiketler,
#         Kayitli aramalar, Kisiler, Posta kutulari. Paneller: "Inbox Radar - Ajanda.py"
#         Not: her maile not; "mail hazirla" Outlook'ta yanit penceresi acar, GONDERMEZ (Gonder'e kullanici basar).
#         Arayuz dili: Turkce / English (sag ustten secilir, ayar dosyasinda saklanir)
#         Kelime icinde de arar: "plan" -> "planlama" (en az 3 harf)
#         Turkce harf farki onemsiz: "isci" -> "İşçi"
#         Sutun basligina tiklayinca o sutuna gore siralar (tekrar tiklayinca ters)
#
# Sag tik: bu kisiden gelenler / bu kisiyi haric tut / bu yazisma (konu) / bu kisiyle tum yazismalar /
#          o gunun mailleri / AI'a gonder (sadece bu mail, mail + yazisma gecmisi, tum konu, secili mailler).
#          AI'a gonder: temizlenmis metni onizlemede gosterir; tamami ya da secili kismi panoya kopyalanir,
#          istenirse Claude / ChatGPT / Copilot / Gemini acilir -> Ctrl+V, Enter.
#          Program hicbir yere kendisi veri gondermez.
#
# Mod:    Anlik -> arka planda Outlook'u dinler, yeni mail saniyeler icinde gelir
#         Elle  -> arka planda hicbir sey calismaz; sadece "Simdi guncelle" ile

import functools, os, queue, re, sys, subprocess, threading, importlib.util, tkinter as tk
from tkinter import ttk, messagebox

BASE = os.path.dirname(os.path.abspath(__file__))
_spec = importlib.util.spec_from_file_location("ortak", os.path.join(BASE, "Inbox Radar - Ortak.py"))
ortak = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(ortak)

LISTENER = os.path.join(BASE, "Inbox Radar - Dinleyici.pyw")
PYTHONW = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
DATA = ortak.DATA

def own_cmd(*args, listener=False):
    """Kendini baslatma komutu: exe ise exe'nin kendisi, degilse pythonw + dosya."""
    if ortak.FROZEN:
        return [sys.executable] + (["--dinleyici"] if listener else []) + list(args)
    return [PYTHONW, LISTENER if listener else os.path.abspath(__file__)] + list(args)
STARTUP_LNK = os.path.join(os.environ["APPDATA"], r"Microsoft\Windows\Start Menu\Programs\Startup\Inbox Radar.lnk")
NO_WINDOW = 0x08000000 | 0x00000008   # CREATE_NO_WINDOW | DETACHED_PROCESS
LIMIT = 1000

TR_CLASS = {"i": "[iıİI]", "s": "[sşSŞ]", "g": "[gğGĞ]", "u": "[uüUÜ]", "o": "[oöOÖ]", "c": "[cçCÇ]"}


def highlight_regex(query):
    terms = []
    for tok in ortak.WORD.findall(ortak.norm(query)):
        if tok.startswith("-") or tok in ortak.OPS_AND | ortak.OPS_OR | ortak.OPS_NOT or tok in "()":
            continue
        fm = re.match(r'([^\s():"]+):(.*)$', tok)
        if fm and fm.group(1) in ortak.FIELDS:
            tok = fm.group(2)
        w = tok.strip('"').strip(".,;:!?")
        if len(w) >= ortak.MIN_LEN:
            terms.append("".join(TR_CLASS.get(ch, re.escape(ch)) for ch in w))
    return re.compile("|".join(terms), re.IGNORECASE) if terms else None


SUBJ_PREFIX = re.compile(r"^\s*((re|fw|fwd|aw|wg|rv|r|tr|sv|vs|ynt|ilt|ileti|yanit|antw|res|enc)\s*(\[\d+\])?\s*:\s*)+", re.I)

def konu_kok(s):
    """RE:/FW:/YNT: gibi onekleri atar: ayni yazisma zincirini bulmak icin."""
    return re.sub(r"\s+", " ", SUBJ_PREFIX.sub("", s or "")).strip().lower()

def plain_name(sender):
    return re.sub(r"\s*<.*>$", "", sender or "").strip() or ortak.smtp_of(sender) or (sender or "").strip() or L("(gönderen boş)", "(no sender)")


_spec2 = importlib.util.spec_from_file_location("ai", os.path.join(BASE, "Inbox Radar - AI.py"))
ai = importlib.util.module_from_spec(_spec2); _spec2.loader.exec_module(ai)
_spec3 = importlib.util.spec_from_file_location("ajanda", os.path.join(BASE, "Inbox Radar - Ajanda.py"))
ajanda = importlib.util.module_from_spec(_spec3); _spec3.loader.exec_module(ajanda)

L = ai.L                      # L("Türkçe metin", "English text") -> secili arayuz diline gore
ALL = L("Tümü", "All")
PRESETS = [("all", "Tümü", "All"), ("today", "Bugün", "Today"), ("7", "Son 7 gün", "Last 7 days"),
           ("30", "Son 30 gün", "Last 30 days"), ("91", "Son 3 ay", "Last 3 months"), ("year", "Bu yıl", "This year"),
           ("lastyear", "Geçen yıl", "Last year"), ("range", "Aralık", "Range")]
PRESET_KEY = {L(tr, en): k for k, tr, en in PRESETS}
PRESET_LABEL = {k: L(tr, en) for k, tr, en in PRESETS}


def start_listener():
    subprocess.Popen(own_cmd(listener=True), cwd=DATA, creationflags=NO_WINDOW, close_fds=True)


def set_startup(on):
    if on:
        import win32com.client
        sh = win32com.client.Dispatch("WScript.Shell")
        s = sh.CreateShortcut(STARTUP_LNK)
        cmd = own_cmd(listener=True)
        s.TargetPath = cmd[0]
        s.Arguments = " ".join(f'"{c}"' if " " in c else c for c in cmd[1:])
        s.WorkingDirectory = DATA
        s.WindowStyle = 7
        s.Description = "Inbox Radar - anlik mod"
        s.Save()
    elif os.path.exists(STARTUP_LNK):
        os.remove(STARTUP_LNK)


def table_worker(todo, done):
    """Ayri is parcacigi: istenen mailin HTML'ini Outlook'tan sadece okur, tablolarini dondurur. Outlook'u kendisi acmaz."""
    import pythoncom, win32com.client
    pythoncom.CoInitialize()
    while True:
        k, eid, sid = todo.get()
        while not todo.empty():                      # arada baska maile gecildiyse sadece sonuncusu
            k, eid, sid = todo.get()
        found = it = None
        try:
            it = win32com.client.GetActiveObject("Outlook.Application").GetNamespace("MAPI").GetItemFromID(eid, sid)
            found = ortak.html_tables(it.HTMLBody) if it.BodyFormat == 2 else []      # 2: olFormatHTML
        except Exception:
            pass
        it = None
        done.put((k, found))


class App:
    hint = staticmethod(ai.hint)          # paneller de ayni "?" isaretini kullanir

    PANELS = ("today", "actions", "people", "aihist", "groups", "docs", "files", "letters")      # sagda mail listesi yerine acilan ekranlar
    ai_closing = ai.CLOSING

    def __init__(self, root):
        self.root = root
        self.db = ortak.connect()
        self.db.create_function("konu_kok", 1, konu_kok, deterministic=True)
        self.db.create_function("gkey", 1, ortak.sender_key, deterministic=True)
        self.db.create_function("sessiz", 1, functools.lru_cache(20000)(ortak.is_quiet), deterministic=True)
        self.db.create_function("kucuk", 1, lambda t: (t or "").replace("I", "ı").replace("İ", "i").casefold(), deterministic=True)
        sys.setswitchinterval(0.0003)       # arka plan isi surerken pencere sirasini hemen alsin (yoksa her satirda 5 ms bekler)
        self.after_id = None
        self.update_proc = None
        root.title("Inbox Radar")
        root.geometry("1400x800")
        style = ttk.Style()
        style.configure("Treeview", rowheight=24, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

        # --- sol agac + sag panel
        self.main = ttk.PanedWindow(root, orient="horizontal")
        navf = ttk.Frame(self.main, padding=(8, 8, 4, 8)); self.main.add(navf, weight=0)
        self.right = ttk.Frame(self.main); self.main.add(self.right, weight=1)
        self.mailf = ttk.Frame(self.right)
        self.panels = {"mail": self.mailf}
        self.last_nav = "all"
        self.build_nav(navf)
        qf = ttk.Frame(navf); qf.pack(anchor="w", pady=(6, 0))
        self.quiet = tk.BooleanVar(value=self.meta("quiet") == "1")
        ttk.Checkbutton(qf, text=L("Sessiz: sistem maillerini gizle", "Quiet: hide system mails"), variable=self.quiet, command=self.quiet_changed).pack(side="left", padx=(0, 6))
        ai.hint(qf, L("Sistem ve ortak kutu maillerini gizler (Aconex, doküman kontrol, no-reply).\n★ mailler her zaman görünür. Arama ya da filtre varken gizlemez.",
                       "Hides system and shared-mailbox mails (Aconex, document control, no-reply).\n★ mails always stay visible. Nothing is hidden while you search or filter.")).pack(side="left")

        # --- ust satir: arama
        top = ttk.Frame(self.mailf, padding=(10, 10, 10, 4)); top.pack(fill="x")
        ttk.Label(top, text=L("Ara:", "Search:"), font=("Segoe UI", 11)).pack(side="left")
        self.q = tk.StringVar()
        e = ttk.Entry(top, textvariable=self.q, font=("Segoe UI", 12))
        e.pack(side="left", fill="x", expand=True, padx=(6, 10)); e.focus()
        self.q.trace_add("write", lambda *a: self.schedule())
        ttk.Button(top, text="💾", width=3, command=self.save_search).pack(side="left", padx=(0, 8))
        ai.hint(top, L("boşluk = VE\nvirgül = VEYA\n-kelime = hariç\n\"…\" = aynen\nnot:kelime = notlarında ara\n\n💾 = bu aramayı kaydet",
                       "space = AND\ncomma = OR\n-word = exclude\n\"…\" = exact\nnot:word = search in your notes\n\n💾 = save this search")
                ).pack(side="left", padx=(0, 14))
        ttk.Label(top, text=L("Posta kutusu:", "Mailbox:")).pack(side="left")
        self.store_btn = ttk.Button(top, text=ALL + " ▾", width=30, command=self.store_dialog)
        self.store_btn.pack(side="left", padx=(6, 0))
        self.ui_lang = tk.StringVar(value=ai.UI_LANG)
        lc = ttk.Combobox(top, textvariable=self.ui_lang, values=list(ai.UI_LANGS), state="readonly", width=8)
        lc.pack(side="right"); lc.bind("<<ComboboxSelected>>", lambda e: self.change_language())
        ttk.Label(top, text=L("Dil:", "Language:")).pack(side="right", padx=(14, 4))

        # --- filtre satiri (Excel filtresi gibi)
        flt = ttk.Frame(self.mailf, padding=(10, 0, 10, 4)); flt.pack(fill="x")
        ttk.Label(flt, text=L("Filtre ▸  Kimden:", "Filter ▸  From:")).pack(side="left")
        self.f_from = tk.StringVar(); self.f_subj = tk.StringVar(); self.f_to = tk.StringVar()
        ttk.Entry(flt, textvariable=self.f_from, width=16).pack(side="left", padx=(4, 10))
        ttk.Label(flt, text=L("Kime/CC:", "To/CC:")).pack(side="left")
        ttk.Entry(flt, textvariable=self.f_to, width=16).pack(side="left", padx=(4, 10))
        ttk.Label(flt, text=L("Konu:", "Subject:")).pack(side="left")
        ttk.Entry(flt, textvariable=self.f_subj, width=20).pack(side="left", padx=(4, 10))
        for v in (self.f_from, self.f_subj, self.f_to):
            v.trace_add("write", lambda *a: self.schedule())
        flt = ttk.Frame(self.mailf, padding=(10, 0, 10, 6)); flt.pack(fill="x")      # ikinci satir: tek satira sigmiyordu
        ttk.Label(flt, text=L("Tarih:", "Date:")).pack(side="left")
        self.f_preset = tk.StringVar(value=ALL)
        pc = ttk.Combobox(flt, textvariable=self.f_preset, state="readonly", width=12,
                          values=list(PRESET_KEY))
        pc.pack(side="left", padx=(4, 4)); pc.bind("<<ComboboxSelected>>", lambda e: self.preset_changed())
        self.f_d1 = tk.StringVar(); self.f_d2 = tk.StringVar()
        self.d1e = ttk.Entry(flt, textvariable=self.f_d1, width=11); self.d1e.pack(side="left")
        ttk.Label(flt, text="–").pack(side="left", padx=2)
        self.d2e = ttk.Entry(flt, textvariable=self.f_d2, width=11); self.d2e.pack(side="left", padx=(0, 10))
        for v in (self.f_d1, self.f_d2):
            v.trace_add("write", lambda *a: self.schedule())
        ttk.Label(flt, text=L("Gönderen:", "Sender:")).pack(side="left")
        self.f_sender = tk.StringVar(value=ALL)
        self.sender_cb = ttk.Combobox(flt, textvariable=self.f_sender, state="readonly", width=34)
        self.sender_cb.pack(side="left", padx=(4, 10))
        self.sender_cb.bind("<<ComboboxSelected>>", lambda e: self.search(keep_senders=True))
        self.sender_map = {}
        ttk.Button(flt, text=L("Filtreleri temizle", "Clear filters"), command=self.clear_filters).pack(side="left")

        # --- sag tik ile eklenen filtreler burada gorunur
        self.x = {}   # sender / not_senders / thread / person
        self.xbar = ttk.Frame(self.mailf, padding=(10, 0, 10, 4))
        self.xlabel = ttk.Label(self.xbar, text="", foreground="#1F4E78", font=("Segoe UI", 10, "bold"))
        self.xlabel.pack(side="left")
        ttk.Button(self.xbar, text=L("✕ Bu filtreyi kaldır", "✕ Remove this filter"), command=self.clear_extra).pack(side="left", padx=10)
        self.xbar_anchor = flt

        # --- ikinci satir: mod ve guncelleme
        bar = ttk.Frame(root, padding=(10, 4, 10, 6)); bar.pack(side="bottom", fill="x")
        self.main.pack(fill="both", expand=True)
        self.mailf.pack(fill="both", expand=True)
        ttk.Label(bar, text=L("Güncelleme:", "Update:")).pack(side="left")
        self.mode = tk.StringVar(value=self.meta("mode", "anlik"))
        ttk.Radiobutton(bar, text=L("Anlık", "Live"), value="anlik",
                        variable=self.mode, command=self.change_mode).pack(side="left", padx=6)
        ttk.Radiobutton(bar, text=L("Elle", "Manual"), value="elle",
                        variable=self.mode, command=self.change_mode).pack(side="left", padx=6)
        ai.hint(bar, L("Anlık: arka planda dinler, yeni mail gelince ekler.\nElle: sadece sen “Şimdi güncelle”ye basınca okur.",
                       "Live: listens in the background and adds new mails.\nManual: reads only when you press “Update now”.")
                ).pack(side="left", padx=(2, 0))
        self.btn = ttk.Button(bar, text=L("Şimdi güncelle", "Update now"), command=self.update_now)
        self.btn.pack(side="left", padx=10)
        self.bk_btn = ttk.Button(bar, text=L("Yedek", "Backup"), command=self.backup_dialog)
        self.bk_btn.pack(side="left", padx=(0, 10))
        ttk.Button(bar, text=L("ⓘ Bilgi", "ⓘ Info"), command=self.info_dialog).pack(side="left", padx=(0, 10))
        self.new_btn = tk.Label(bar, foreground="#FFFFFF", background="#2E7D32", font=("Segoe UI", 9, "bold"), padx=8, pady=3, cursor="hand2")
        self.new_btn.bind("<Button-1>", lambda e: self.open_releases())        # yeni surum cikinca gorunur
        self.count = ttk.Label(bar, text="", font=("Segoe UI", 10, "bold"))
        self.count.pack(side="right")
        self.status = ttk.Label(bar, text="", foreground="#555")
        self.status.pack(side="left", padx=6)

        # --- sonuc listesi + onizleme
        self.build_focus()
        pw = ttk.PanedWindow(self.mailf, orient="vertical"); pw.pack(fill="both", expand=True, padx=10, pady=(0, 4))
        lf = ttk.Frame(pw); pw.add(lf, weight=1)
        self.pw, self.lf = pw, lf
        cols = ("onem", "tarih", "kimden", "konu", "etiket", "klasor")
        self.tree = ttk.Treeview(lf, columns=cols, show="headings", selectmode="extended")
        self.titles = {"onem": "★", "tarih": L("Tarih", "Date"), "kimden": L("Kimden", "From"), "konu": L("Konu", "Subject"), "etiket": L("Etiket", "Tags"), "klasor": L("Klasör", "Folder")}
        self.sort_col, self.sort_desc = "tarih", True
        self.tree.tag_configure("star", background="#FFF4CC")                                # bana ozel
        self.tree.tag_configure("unread", font=("Segoe UI", 10, "bold"))                     # Outlook'ta okunmamis
        self.tree.tag_configure("at", background="#E8F1FB")                                  # adim geciyor
        self.tree.tag_configure("act", foreground="#C55A11")                                 # aksiyon listesinde
        for c, w in (("onem", 60), ("tarih", 140), ("kimden", 190), ("konu", 470), ("etiket", 110), ("klasor", 200)):
            self.tree.heading(c, text=self.titles[c], command=(lambda c=c: self.sort_by(c)) if c != "etiket" else "")
            self.tree.column(c, width=w, anchor="w")
        self.update_headings()
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True); sb.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.show())
        self.tree.bind("<Double-1>", lambda e: self.open_in_outlook())
        self.tree.bind("<Button-3>", self.context_menu)
        self.tree.bind("<Delete>", self.remove_from_view)
        root.bind("<Control-z>", self.undo_key); root.bind("<Control-Z>", self.undo_key)
        root.bind("<Control-Shift-S>", lambda e: self.open_ai("only"))
        root.bind("<Control-Shift-s>", lambda e: self.open_ai("only"))

        rf = ttk.Frame(pw); pw.add(rf, weight=1)
        tb = ttk.Frame(rf); tb.pack(fill="x", pady=(4, 2))
        ttk.Button(tb, text=L("Outlook'ta aç", "Open in Outlook"), command=self.open_in_outlook).pack(side="left")
        ttk.Button(tb, text=L("AI'a gönder…", "Send to AI…"), command=lambda: self.open_ai("only")).pack(side="left", padx=6)
        self.sn_btn = ttk.Button(tb, text=L("Ertele ▾", "Snooze ▾"), command=self.snooze_popup); self.sn_btn.pack(side="left", padx=(0, 6))
        self.fu_btn = ttk.Button(tb, text=L("Takip maili…", "Follow-up…"), command=self.follow_up); self.fu_btn.pack(side="left", padx=(0, 6))
        ttk.Button(tb, text=L("▶ Tek tek", "▶ One by one"), command=self.focus_start).pack(side="left", padx=(0, 6))
        ttk.Button(tb, text=L("📊 Excel'e aktar", "📊 Export to Excel"), command=self.export_list).pack(side="left")
        ai.hint(tb, L("Çift tık: Outlook'ta aç\nSağ tık: aksiyon, etiket, filtre, AI\nCtrl: çoklu seçim",
                      "Double-click: open in Outlook\nRight-click: action, tag, filter, AI\nCtrl: multi-select")).pack(side="left", padx=8)
        lp = ttk.PanedWindow(rf, orient="horizontal"); lp.pack(fill="both", expand=True)
        self.tb, self.lp = tb, lp
        mf = ttk.Frame(lp); lp.add(mf, weight=3)
        nf = ttk.Frame(lp, padding=(8, 0, 0, 0)); lp.add(nf, weight=1)
        self.txt = tk.Text(mf, wrap="word", font=("Segoe UI", 10), padx=8, pady=6)
        sb2 = ttk.Scrollbar(mf, orient="vertical", command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb2.set)
        self.txt_sbx = ttk.Scrollbar(mf, orient="horizontal", command=self.txt.xview); self.txt.configure(xscrollcommand=self.txt_sbx.set)
        sb2.pack(side="right", fill="y"); self.txt.pack(side="left", fill="both", expand=True)
        self.txt.bind("<Configure>", self.table_resize, add="+")
        self.build_note(nf)
        self.txt.tag_configure("table", font=("Consolas", 10), wrap="none", background="#F6F8FB")      # yana tasarsa Shift + tekerlek
        self.tables, self.table_q, self.table_job = {}, None, None
        self.txt.tag_configure("hl", background="#ffe066")
        self.txt.tag_configure("head", font=("Segoe UI", 10, "bold"))
        self.txt.tag_configure("headv", foreground="#444")
        self.txt.tag_configure("more", foreground="#0563C1", underline=True)
        self.txt.tag_configure("rule", foreground="#BBB")
        self.txt.tag_configure("doc", foreground="#0563C1")
        self.txt.tag_bind("doc", "<Enter>", lambda e: self.txt.config(cursor="hand2"))
        self.txt.tag_bind("doc", "<Leave>", lambda e: self.txt.config(cursor=""))
        self.txt.tag_bind("doc", "<ButtonRelease-1>", self.doc_click)
        self.txt.tag_configure("tail", foreground="#888", font=("Segoe UI", 9))
        self.txt.tag_bind("tail", "<Enter>", lambda e: self.txt.config(cursor="hand2"))
        self.txt.tag_bind("tail", "<Leave>", lambda e: self.txt.config(cursor=""))
        self.txt.tag_configure("outside", foreground="#B26B00", font=("Segoe UI", 9))
        self.txt.tag_configure("sub", font=("Segoe UI", 10, "bold"), foreground="#1F4E79", spacing1=2, spacing3=2)
        self.txt.tag_bind("sub", "<Enter>", lambda e: self.txt.config(cursor="hand2"))
        self.txt.tag_bind("sub", "<Leave>", lambda e: self.txt.config(cursor=""))
        self.txt.tag_bind("ailink", "<Button-1>", lambda e: self.open_ai_hist(self.shown_k))
        self.txt.tag_bind("more", "<Enter>", lambda e: self.txt.config(cursor="hand2"))
        self.txt.tag_bind("more", "<Leave>", lambda e: self.txt.config(cursor=""))

        self.ActionsPanel, self.PeoplePanel, self.AIPanel, self.GroupsPanel, self.DocsPanel, self.FilesPanel, self.TodayPanel, self.LettersPanel = ajanda.make(L, ortak, self)
        self.ai_watch = None
        self.iid_key = {}
        self.hidden_stores = set(self.json_meta("stores_hide"))
        self.nav_silent = "all"; self.nav.selection_set("all")
        self.count.config(text=L("Yükleniyor…", "Loading…"))
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.steps = [self.first_view, self.load_stores, self.refresh_nav, self.refresh_status, self.start_onem, self.clean_temp, self.daily_backup, self.daily_version]
        root.after(30, self.next_step)       # once pencere cizilsin, gerisi sirayla arkadan

    def next_step(self):
        """Acilis isleri tek tek yapilir; aralarda pencere tiklamalara cevap verir."""
        if self.steps:
            self.root.update_idletasks()
            self.steps.pop(0)()
            self.root.update_idletasks()
            self.root.after(15, self.next_step)

    def first_view(self):
        """Gunun ilk acilisi: ozet; sonra hep mail listesi."""
        if self.meta("summary_day") != self.today() and self.db.execute("select 1 from mails limit 1").fetchone():
            self.nav.selection_set("today")
        else:
            self.first_list()

    def refresh_today(self):
        if "letters" in self.panels:
            self.panels["letters"].stale = True          # bir sonraki acilista yeni mailler de okunsun
        p = self.panels.get("today")
        if p is not None and p.winfo_ismapped():
            p.load()

    def first_list(self):
        if not self.tree.get_children():     # bu arada arama yapildiysa tekrar etme
            self.search()

    def clean_temp(self):
        try:
            ai.clean_old_att_dirs()          # AI icin alinan ek kopyalari: 1 saatten eskiler silinir
        except Exception:
            pass

    # ---------------------------------------------------------- yedek
    def backup_dir(self):
        return ai.load_settings().get("yedek") or os.path.join(ortak.DATA, "Cikti", "Yedek")

    def daily_backup(self):
        """Gunde bir kez; pencere gunlerce acik kalsa da saatte bir bakar."""
        import datetime as dt
        if self.meta("backup_at")[:10] != f"{dt.date.today():%Y-%m-%d}":
            self.backup_now()
        else:
            self.show_backup()
        self.root.after(3600 * 1000, self.daily_backup)

    def backup_now(self, done=None):
        import threading, queue, datetime as dt
        if getattr(self, "backup_busy", False):
            return
        self.backup_busy = True
        folder, local, out = self.backup_dir(), os.path.join(ortak.DATA, "Cikti", "Yedek"), queue.Queue()
        def work():                                  # bulut klasoru yavas olabilir: pencere beklemesin
            err = ""
            try:
                p = ortak.backup(folder)
            except Exception as e:
                err = str(e)
                try:
                    p = ortak.backup(local)          # klasore ulasilamadi: hic olmazsa bu bilgisayarda dursun
                except Exception as e2:
                    p, err = "", str(e2)
            out.put((p, err))
        def poll():
            try:
                p, err = out.get_nowait()
            except queue.Empty:
                self.root.after(200, poll); return
            self.backup_busy = False
            if p and not err:
                self.set_meta("backup_at", f"{dt.datetime.now():%Y-%m-%d %H:%M}")
            self.set_meta("backup_err", err)
            self.show_backup()
            if done:
                done(p, err)
        threading.Thread(target=work, daemon=True).start()
        self.root.after(200, poll)

    def show_backup(self):
        at, err = self.meta("backup_at"), self.meta("backup_err")
        d = f" {at[8:10]}.{at[5:7]}" if at else ""
        self.bk_btn.config(text=L("Yedek", "Backup") + (" ⚠" if err else " ✓" + d if at else ""))

    def backup_dialog(self):
        from tkinter import filedialog
        w = tk.Toplevel(self.root); w.title(L("Yedek", "Backup")); w.transient(self.root); w.resizable(False, False)
        f = ttk.Frame(w, padding=14); f.pack()
        ttk.Label(f, justify="left", text=L(
            "Notların, etiketlerin, aksiyonların, ertelediklerin, kayıtlı aramaların\nve AI cevapların günde bir kez yedeklenir (son 30 yedek durur).\nMailler yedeklenmez, onlar Outlook'tan yeniden okunur.",
            "Your notes, tags, actions, snoozed mails, saved searches and\nAI answers are backed up once a day (last 30 are kept).\nMails are not backed up, they can be read again from Outlook.")).pack(anchor="w")
        info = ttk.Label(f, justify="left", foreground="#1F4E78", wraplength=520); info.pack(anchor="w", pady=10)
        def fill():
            err = self.meta("backup_err")
            info.config(text=L("Klasör: ", "Folder: ") + self.backup_dir() + "\n" + L("Son yedek: ", "Last backup: ") + (self.meta("backup_at") or "-")
                        + ((L("\n⚠ Klasöre yazılamadı, yedek bu bilgisayara alındı: ", "\n⚠ Folder not reachable, backup kept on this computer: ") + err) if err else ""))
        def now():
            info.config(text=L("Yedekleniyor…", "Backing up…"))
            self.backup_now(lambda p, err: w.winfo_exists() and (fill(), None if p or err else info.config(text=L("Yedeklenecek bir şey yok", "Nothing to back up"))))
        def change():
            d = filedialog.askdirectory(parent=w, title=L("Yedek klasörü", "Backup folder"), mustexist=True)
            if d:
                s = ai.load_settings(); s["yedek"] = os.path.normpath(d); ai.save_settings(s); now()
        def back():
            p = filedialog.askopenfilename(parent=w, initialdir=self.backup_dir(), filetypes=[("Inbox Radar", ortak.BACKUP_NAME + "*.json")])
            if p and messagebox.askyesno(L("Yedek", "Backup"), L("Yedekte olup burada olmayan kayıtlar eklenecek.\nŞimdiki kayıtların silinmez ve değişmez. Devam?",
                                                              "Entries missing here will be added from the backup.\nNothing you have now is deleted or changed. Continue?"), parent=w):
                self.restore_from(p, w)
        b = ttk.Frame(f); b.pack(anchor="w")
        for t, c in ((L("Şimdi yedekle", "Back up now"), now), (L("Klasörü değiştir…", "Change folder…"), change), (L("Geri yükle…", "Restore…"), back)):
            ttk.Button(b, text=t, command=c).pack(side="left", padx=(0, 8))
        fill()

    # ---------------------------------------------------------- yeni surum uyarisi
    def daily_version(self):
        """Gunde bir kez GitHub'daki son surum numarasina bakar. Internet yoksa sessizce gecer; Bilgi penceresinden kapatilir."""
        import threading, queue
        self.show_new()
        self.root.after(6 * 3600 * 1000, self.daily_version)
        if self.meta("ver_off") == "1" or self.meta("ver_day") == self.today():
            return
        out = queue.Queue()
        def work():
            try:
                out.put(ortak.latest_version())
            except Exception:
                out.put("")
        def poll():
            try:
                tag = out.get_nowait()
            except queue.Empty:
                self.root.after(300, poll); return
            if tag:
                self.set_meta("ver_day", self.today()); self.set_meta("ver_tag", tag); self.show_new()
        threading.Thread(target=work, daemon=True).start(); self.root.after(300, poll)

    def show_new(self):
        tag = self.meta("ver_tag")
        if self.meta("ver_off") != "1" and ortak.newer(tag):
            self.new_btn.config(text=L(f"⬇ Yeni sürüm çıktı: {tag}", f"⬇ New version: {tag}")); self.new_btn.pack(side="left", padx=(0, 10), before=self.status)
        else:
            self.new_btn.pack_forget()

    def open_releases(self):
        import webbrowser
        webbrowser.open(ortak.RELEASES + "/latest")

    # ---------------------------------------------------------- program bilgisi
    def info_rows(self):
        import datetime as dt
        d = lambda s: f"{s[8:10]}.{s[5:7]}.{s[:4]}{s[10:16]}" if s else "-"
        num = lambda n: f"{n:,}".replace(",", ".")
        prog = sys.executable if ortak.FROZEN else max((os.path.join(ortak.BASE, f) for f in os.listdir(ortak.BASE)
                                                        if f.startswith("Inbox Radar - ") and f.endswith((".py", ".pyw"))), key=os.path.getmtime)
        n, a, b = self.db.execute("select count(*), min(nullif(received, '')), max(received) from mails").fetchone()
        size = sum(os.path.getsize(ortak.DB_PATH + x) for x in ("", "-wal") if os.path.exists(ortak.DB_PATH + x))
        err = self.meta("backup_err")
        return [(L("Sürüm", "Version"), ortak.VERSION),
                (L("Geliştiren", "Author"), ortak.AUTHOR),
                (L("Program dosyası", "Program file"), d(dt.datetime.fromtimestamp(os.path.getmtime(prog)).strftime("%Y-%m-%d %H:%M"))),
                (L("Mail sayısı", "Mails"), num(n)),
                (L("İlk / son mail", "First / last mail"), f"{d((a or '')[:10])}  –  {d(b)}"),
                (L("Posta kutusu", "Mailboxes"), str(len(self.all_stores()))),
                (L("Güncelleme", "Update"), (L("Anlık", "Live") if self.mode.get() == "anlik" else L("Elle", "Manual")) + L(", son: ", ", last: ") + d(self.meta("last_update"))),
                (L("Son yedek", "Last backup"), d(self.meta("backup_at")) + ("  ⚠" if err else "")),
                (L("Veritabanı", "Database"), f"{num(round(size / 1048576))} MB"),
                (L("Veri klasörü", "Data folder"), os.path.dirname(ortak.DB_PATH))]

    def info_dialog(self):
        import webbrowser
        w = tk.Toplevel(self.root); w.title(L("Program bilgisi", "Program info")); w.transient(self.root); w.resizable(False, False)
        w.bind("<Escape>", lambda e: w.destroy())
        f = ttk.Frame(w, padding=16); f.pack()
        ttk.Label(f, text="Inbox Radar", font=("Segoe UI", 16, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(f, foreground="#555", text=L("Outlook maillerinde arama ve takip. Outlook'u sadece okur, hiçbir maili değiştirmez, silmez, göndermez.",
                                               "Search and follow-up for Outlook mails. It only reads Outlook: never changes, deletes or sends a mail."),
                  wraplength=560, justify="left").grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 10))
        rows = self.info_rows(); r = 2
        for r, (a, b) in enumerate(rows, 2):
            ttk.Label(f, text=a, font=("Segoe UI", 10, "bold")).grid(row=r, column=0, sticky="nw", padx=(0, 16), pady=2)
            ttk.Label(f, text=b, wraplength=430, justify="left").grid(row=r, column=1, sticky="w", pady=2)
        ttk.Label(f, text=L("Kısayollar", "Shortcuts"), font=("Segoe UI", 10, "bold")).grid(row=r + 1, column=0, sticky="nw", pady=(10, 2))
        ttk.Label(f, justify="left", text=L("Çift tık: Outlook'ta aç\nDel: listeden çıkar  ·  Ctrl+Z: geri al\nCtrl+Shift+S: AI'a gönder\nTek tek modunda Alt+← / Alt+→ ve Esc",
                                            "Double-click: open in Outlook\nDel: remove from list  ·  Ctrl+Z: undo\nCtrl+Shift+S: send to AI\nOne by one: Alt+← / Alt+→ and Esc")
                  ).grid(row=r + 1, column=1, sticky="w", pady=(10, 2))
        chk = tk.BooleanVar(master=w, value=self.meta("ver_off") != "1"); w.chk = chk
        def ver():
            self.set_meta("ver_off", "" if chk.get() else "1"); self.show_new()
        ttk.Checkbutton(f, variable=chk, command=ver, text=L("Yeni sürüm çıkınca haber ver (günde bir kez GitHub'a bakar, veri göndermez)",
                                                             "Tell me when a new version is out (checks GitHub once a day, sends no data)")
                        ).grid(row=r + 3, column=0, columnspan=2, sticky="w", pady=(12, 0))
        b = ttk.Frame(f); b.grid(row=r + 2, column=0, columnspan=2, sticky="w", pady=(14, 0))
        def copy():
            self.copy("Inbox Radar\n" + "\n".join(f"{x}: {y}" for x, y in rows[:-1]))      # klasor yolunda kullanici adi var: kopyalanmaz
        for t, c in ((L("Veri klasörünü aç", "Open data folder"), lambda: os.startfile(os.path.dirname(ortak.DB_PATH))),
                     (L("Sürümler (GitHub)", "Releases (GitHub)"), lambda: webbrowser.open(ortak.RELEASES)),
                     (L("Bilgileri kopyala", "Copy info"), copy), (L("Kapat", "Close"), w.destroy)):
            ttk.Button(b, text=t, command=c).pack(side="left", padx=(0, 8))
        self.info_win = w

    def restore_from(self, path, parent=None):
        self.save_note()
        try:
            n = ortak.restore(self.db, path)
        except Exception as e:
            messagebox.showerror(L("Yedek", "Backup"), L("Bu dosya okunamadı: ", "This file could not be read: ") + str(e), parent=parent or self.root); return
        self.db.execute("update mails set onem='' where onem <> '' and k in (select k from onem_off)")
        self.db.execute("update mails set onem='' where onem <> '' and gkey(sender) in (select addr from sender_off)"); self.db.commit()
        self.search(); self.refresh_nav()
        messagebox.showinfo(L("Yedek", "Backup"), L(f"{n} kayıt geri geldi", f"{n} entries restored"), parent=parent or self.root)

    # ---------------------------------------------------------- veri
    def meta(self, k, default=""):
        r = self.db.execute("select v from meta where k=?", (k,)).fetchone()
        return r[0] if r else default

    def set_meta(self, k, v):
        self.db.execute("insert or replace into meta values (?,?)", (k, v)); self.db.commit()

    def json_meta(self, k):
        import json
        try:
            return json.loads(self.meta(k, "[]") or "[]")
        except Exception:
            return []

    def all_stores(self):
        """Veritabanindaki ve Outlook'taki (dinleyicinin gordugu) posta kutulari, mail sayilariyla."""
        counts = dict(self.db.execute("select store, count(*) from mails group by store").fetchall())
        names = sorted(set(counts) | set(self.json_meta("stores_all")), key=str.lower)
        return [(n, counts.get(n, 0)) for n in names]

    def load_stores(self):
        names = [n for n, _ in self.all_stores()]
        hidden = set(self.json_meta("stores_hide")) & set(names)
        shown = [n for n in names if n not in hidden]
        if not hidden:
            label = ALL
        elif len(shown) == 1:
            label = shown[0]
        else:
            label = L(f"{len(shown)} / {len(names)} posta kutusu", f"{len(shown)} / {len(names)} mailboxes")
        self.store_btn.config(text=label + " ▾")
        self.hidden_stores = hidden

    def store_dialog(self):
        """Posta kutusu secimi: Goster = aramada listelensin, Takip et = dinleyici bu kutuyu okusun."""
        import json
        w = tk.Toplevel(self.root); w.title(L("Posta kutuları", "Mailboxes")); w.transient(self.root)
        w.resizable(False, False)
        fr = ttk.Frame(w, padding=12); fr.pack(fill="both", expand=True)
        ttk.Label(fr, text=L("Posta kutusu", "Mailbox"), font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(fr, text=L("Mail", "Mails"), font=("Segoe UI", 10, "bold")).grid(row=0, column=1, padx=12)
        ttk.Label(fr, text=L("Göster", "Show"), font=("Segoe UI", 10, "bold")).grid(row=0, column=2, padx=8)
        ttk.Label(fr, text=L("Takip et", "Follow"), font=("Segoe UI", 10, "bold")).grid(row=0, column=3, padx=8)
        hidden, off = set(self.json_meta("stores_hide")), set(self.json_meta("stores_off"))
        show_v, follow_v = {}, {}
        def apply(*_):
            self.set_meta("stores_hide", json.dumps([n for n, v in show_v.items() if not v.get()], ensure_ascii=False))
            self.set_meta("stores_off", json.dumps([n for n, v in follow_v.items() if not v.get()], ensure_ascii=False))
            self.load_stores(); self.search()
        stores = self.all_stores()
        for i, (n, c) in enumerate(stores, 1):
            show_v[n] = tk.BooleanVar(value=n not in hidden)
            follow_v[n] = tk.BooleanVar(value=n not in off)
            ttk.Label(fr, text=n).grid(row=i, column=0, sticky="w", pady=2)
            ttk.Label(fr, text=f"{c:,}".replace(",", "."), foreground="#555").grid(row=i, column=1, sticky="e", padx=12)
            ttk.Checkbutton(fr, variable=show_v[n], command=apply).grid(row=i, column=2)
            ttk.Checkbutton(fr, variable=follow_v[n], command=apply).grid(row=i, column=3)
        def set_all(var_map, val):
            for v in var_map.values():
                v.set(val)
            apply()
        i = len(stores) + 1
        bf = ttk.Frame(fr); bf.grid(row=i, column=0, columnspan=4, sticky="we", pady=(10, 4))
        ttk.Button(bf, text=L("Hepsini göster", "Show all"), command=lambda: set_all(show_v, True)).pack(side="left")
        ttk.Button(bf, text=L("Hepsini takip et", "Follow all"), command=lambda: set_all(follow_v, True)).pack(side="left", padx=6)
        ttk.Button(bf, text=L("Kapat", "Close"), command=w.destroy).pack(side="right")
        ai.hint(bf, L(
            "Göster: aramada bu kutunun mailleri listelensin.\n"
            "Takip et: yeni mailler bu kutudan okunsun. Kaldırınca eski mailler veritabanında kalır, sadece yenileri eklenmez.\n"
            "Anlık modda değişiklik ~30 sn içinde uygulanır; Elle modda bir sonraki “Şimdi güncelle”de.",
            "Show: list this mailbox's mails in the search.\n"
            "Follow: read new mails from this mailbox. Unticking keeps old mails in the database, only new ones stop.\n"
            "In live mode the change applies within ~30 s; in manual mode at the next “Update now”.")
        ).pack(side="left", padx=6)
        w.bind("<Escape>", lambda e: w.destroy())
        w.grab_set(); w.focus_force()

    def schedule(self):
        if self.after_id:
            self.root.after_cancel(self.after_id)
        self.after_id = self.root.after(300, self.search)

    # ---------------------------------------------------------- onem (★ / @) arka plan
    def start_onem(self):
        """Onem / cevap bilgisi hesaplanmamis mailler icin arka planda hesaplar (ilk seferde ~20 sn)."""
        import threading
        if getattr(self, "onem_busy", False):
            return
        if not self.db.execute("select 1 from mails where onem is null limit 1").fetchone() and \
                self.meta("onem_v", "").startswith(ortak.ONEM_RULES + "|") and ortak.me_ready(self.db):
            return
        self.onem_busy = True
        def work():
            try:
                db2 = ortak.connect()
                n = ortak.fill_onem(db2)
                db2.close()
            except Exception:
                n = 0
            self.root.after(0, lambda: self.onem_done(n))
        threading.Thread(target=work, daemon=True).start()

    def onem_done(self, n):
        self.onem_busy = False
        if n:
            self.search(); self.refresh_nav(); self.refresh_today()

    # ---------------------------------------------------------- sol agac
    REPLY_DAYS, WAIT_DAYS = 30, 2      # cevap listeleri: son 30 gun; "gelmeyen" en az 2 gun once gonderilmis

    def build_nav(self, parent):
        big = self.root.winfo_fpixels("1i") > 120                    # yuksek cozunurluklu ekran
        st = ttk.Style(); st.configure("Nav.Treeview", rowheight=34 if big else 28, font=("Segoe UI", 11), borderwidth=0)
        st.layout("Nav.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        st.map("Nav.Treeview", background=[("selected", "#DCE9FB")], foreground=[("selected", "#12365E")])
        self.icons = {k: tk.PhotoImage(data=v[1 if big else 0], master=self.root) for k, v in ajanda.ICONS.items()}
        self.nav = ttk.Treeview(parent, show="tree", selectmode="browse", style="Nav.Treeview")
        self.nav.column("#0", width=300 if big else 250)
        self.nav.tag_configure("hdr", font=("Segoe UI", 9, "bold"), foreground="#8A94A3")
        self.nav.pack(fill="both", expand=True)
        self.nav_items = [("today", L("Bugün", "Today")), ("hdr:1", L("MAİLLER", "MAILS")), ("all", L("Tüm mailler", "All mails")), ("unread", L("Okunmamış", "Unread")),
                          ("onem", L("Bana özel", "Personal")), ("groups", L("Gruplar", "Groups")),
                          ("docs", L("Transmittal / belge", "Transmittals / docs")), ("files", L("Ekler", "Attachments")),
                          ("hdr:2", L("TAKİP", "FOLLOW-UP")), ("letters", L("Yazışmalar", "Correspondence")), ("bekleyen", L("Cevap bekleyen", "Awaiting my reply")),
                          ("gelmeyen", L("Cevap gelmeyen", "No reply yet")), ("ertelenen", L("Ertelediklerim", "Snoozed")),
                          ("actions", L("Aksiyonlar", "Actions")), ("notlu", L("Notlu mailler", "Mails with notes")),
                          ("cikarilan", L("Çıkardıklarım", "Removed by me")),
                          ("hdr:3", L("DİĞER", "OTHER")), ("people", L("Kişiler", "People")), ("aihist", L("AI geçmişi", "AI history")),
                          ("saved", L("Kayıtlı aramalar", "Saved searches")), ("tags", L("Etiketler", "Tags")),
                          ("stores", L("Posta kutuları", "Mailboxes"))]
        for key, text in self.nav_items:
            if key.startswith("hdr:"):
                self.nav.insert("", "end", iid=key, text=text, tags=("hdr",))
            else:
                self.nav.insert("", "end", iid=key, text=" " + text, image=self.icons[key], open=True)
        ai.hint(parent, L(
            f"↩ ★ maillerde soru/istek olup senin cevaplamadıkların\n⏳ senin sorduğun, {self.WAIT_DAYS}+ gündür cevap gelmeyenler\n(son {self.REPLY_DAYS} gün)",
            f"↩ ★ mails with a question/request you haven't answered\n⏳ your questions with no reply for {self.WAIT_DAYS}+ days\n(last {self.REPLY_DAYS} days)")
        ).pack(anchor="w", pady=(6, 0))
        self.nav.bind("<<TreeviewSelect>>", self.nav_select)
        self.nav.bind("<Button-3>", self.nav_menu)
        self.view, self.nav_silent = "all", False

    def since(self, days):
        import datetime as dt
        return (dt.datetime.now() - dt.timedelta(days=days)).strftime("%Y-%m-%d %H:%M")

    def today(self):
        import datetime as dt
        return f"{dt.date.today():%Y-%m-%d}"

    # ertelenen mail gunu gelene kadar listelerde gorunmez; gunu gelince (o arada cevaplanmadiysa) kesin geri gelir
    AWAKE = "m.k not in (select k from snoozed where until > ?)"
    DUE = (") or (coalesce(m.ben, 0) = {me} and exists (select 1 from snoozed s where s.k = m.k and s.until <= ? and not exists "
           "(select 1 from mails r where r.kok = m.kok and r.kok <> '' and r.ben = {other} and r.received >= s.at)))")

    def view_where(self, view=None):
        v = view or self.view
        if v == "unread":
            return ["m.unread = 1", self.AWAKE], [self.today()]
        if v == "onem":
            return ["m.onem <> ''", self.AWAKE], [self.today()]
        if v == "ertelenen":
            return ["m.k in (select k from snoozed where until > ?)"], [self.today()]
        if v == "bekleyen":
            return [("(" + self.AWAKE + " and m.onem <> '' and m.ask = 1 and m.ben = 0 and m.kok <> '' and m.received >= ? "
                     "and m.k not in (select k from dismissed) "
                     "and not exists (select 1 from mails r where r.kok = m.kok and r.ben = 1 and r.received >= m.received) "
                     "and m.id = (select x.id from mails x where x.kok = m.kok and x.ben = 0 order by x.received desc, x.id limit 1)"
                     + self.DUE.format(me=0, other=1))], [self.today(), self.since(self.REPLY_DAYS), self.today()]
        if v == "gelmeyen":
            return [("(" + self.AWAKE + " and m.ben = 1 and m.ask = 1 and m.kok <> '' and m.received >= ? and m.received <= ? "
                     "and m.k not in (select k from dismissed) "
                     "and not exists (select 1 from mails r where r.kok = m.kok and r.ben = 0 and r.received > m.received) "
                     "and m.id = (select x.id from mails x where x.kok = m.kok and x.ben = 1 order by x.received desc, x.id limit 1)"
                     + self.DUE.format(me=1, other=0))], [self.today(), self.since(self.REPLY_DAYS), self.since(self.WAIT_DAYS), self.today()]
        if v == "notlu":
            return ["m.k in (select k from notes where text <> '')"], []
        if v == "cikarilan":
            return ["(m.k in (select k from dismissed) or m.k in (select k from onem_off) "
                    "or m.sender in (select sender from (select distinct sender from mails limit -1) "      # limit: once tekille
                    "where gkey(sender) in (select addr from sender_off)))"], []
        if v.startswith("tag:"):
            return ["m.k in (select k from tags where tag = ?)"], [v[4:]]
        return [], []

    def count_view(self, view):
        w, a = self.view_where(view)
        try:
            return self.db.execute("select count(*) from mails m where " + " and ".join(f"({c})" for c in w), a).fetchone()[0]
        except Exception:
            return 0

    def refresh_nav(self):
        if not hasattr(self, "nav"):
            return
        labels = dict(self.nav_items)
        cnt = {"unread": self.count_view("unread"), "bekleyen": self.count_view("bekleyen"), "gelmeyen": self.count_view("gelmeyen"),
               "notlu": self.count_view("notlu"), "ertelenen": self.count_view("ertelenen"), "cikarilan": self.count_view("cikarilan"),
               "actions": self.db.execute("select count(*) from actions where done=0").fetchone()[0],
               "aihist": self.db.execute("select count(*) from ai_log").fetchone()[0]}
        for k, n in cnt.items():
            self.nav.item(k, text=" " + labels[k] + (f"  ({n})" if n else ""))
        sel = self.nav.selection()
        for parent, rows, pre in (("tags", self.db.execute("select tag, count(*) from tags group by tag order by tag collate nocase").fetchall(), "tag:"),
                                  ("saved", [(r[0], None) for r in self.db.execute("select name from saved order by name collate nocase")], "saved:")):
            for c in self.nav.get_children(parent):
                self.nav.delete(c)
            for name, n in rows:
                self.nav.insert(parent, "end", iid=pre + name, text=f"   {name}" + (f"  ({n})" if n else ""))
        if sel and self.nav.exists(sel[0]):
            self.select_nav(sel[0])

    def select_nav(self, key):
        """Agacta secimi degistirir ama gorunumu yeniden yuklemez."""
        if self.nav.exists(key) and self.nav.selection() != (key,):
            self.nav_silent = key
            self.nav.selection_set(key)
        if self.nav.exists(key):
            self.nav.see(key)

    def nav_select(self, e=None):
        sel = self.nav.selection()
        if not sel:
            return
        key = sel[0]
        if self.nav_silent:
            silent, self.nav_silent = self.nav_silent, False
            if silent == key:
                return
        if not key.startswith("hdr:"):
            self.focus_end()
        if key.startswith("hdr:"):               # bolum basligi: secilmez
            self.select_nav(self.last_nav); return
        if key in ("tags", "saved"):
            if not self.nav.get_children(key):
                self.count.config(text=L("Sağ tık → Etiket ile maillere etiket ekle" if key == "tags" else "Arama satırındaki 💾 ile aramayı kaydet",
                                         "Right-click → Tag to tag mails" if key == "tags" else "Use 💾 in the search row to save a search"))
            return
        if key == "stores":
            self.store_dialog(); self.select_nav(self.last_nav); return
        if getattr(self, "saved_on", False) and not key.startswith("saved:") and key not in self.PANELS:
            self.saved_on = False
            self.clear_inputs(); self.x = {}; self.update_xbar()      # kayitli aramadan cikinca filtreleri de gitsin
        self.last_nav = key
        if key in self.PANELS:
            self.show_panel(key); return
        if key.startswith("saved:"):
            self.show_panel("mail"); self.apply_saved(key[6:]); return
        self.view = key
        self.show_panel("mail")
        if key in ("bekleyen", "gelmeyen") and (self.sort_col, self.sort_desc) != ("tarih", True):
            self.sort_col, self.sort_desc = "tarih", True; self.update_headings()
        self.search()

    def show_panel(self, name):
        if name != "mail":
            self.save_note()
        if name not in self.panels:
            cls = {"actions": self.ActionsPanel, "people": self.PeoplePanel, "aihist": self.AIPanel,
                   "groups": self.GroupsPanel, "docs": self.DocsPanel, "files": self.FilesPanel, "today": self.TodayPanel, "letters": self.LettersPanel}[name]
            self.panels[name] = cls(self.right)
        for k, p in self.panels.items():
            if k != name:
                p.pack_forget()
        self.panels[name].pack(fill="both", expand=True)
        p = self.panels[name]
        if name in ("actions", "aihist", "today"):
            p.load()
        elif name in ("people", "groups", "docs", "files", "letters") and (not p.loaded or getattr(p, "stale", False)):
            self.root.after(50, p.load)

    def nav_menu(self, ev):
        iid = self.nav.identify_row(ev.y)
        if not iid or not (iid.startswith("tag:") or iid.startswith("saved:")):
            return
        m = tk.Menu(self.root, tearoff=0)
        if iid.startswith("tag:"):
            t = iid[4:]
            m.add_command(label=L(f"“{t}” etiketini yeniden adlandır…", f"Rename tag “{t}”…"), command=lambda: self.rename_tag(t))
            m.add_command(label=L(f"“{t}” etiketini sil", f"Delete tag “{t}”"), command=lambda: self.delete_tag(t))
        else:
            n = iid[6:]
            m.add_command(label=L(f"“{n}” aramasını sil", f"Delete search “{n}”"), command=lambda: self.delete_saved(n))
        try:
            m.tk_popup(ev.x_root, ev.y_root)
        finally:
            m.grab_release()

    # ---------------------------------------------------------- satir isaretleri (⚑ 📝 etiket)
    def act_keys(self):
        return {r[0] for r in self.db.execute("select k from actions where done=0")}

    def decor_sets(self):
        tags = dict(self.db.execute("select k, group_concat(tag, ', ') from tags group by k").fetchall())
        noted = {r[0] for r in self.db.execute("select k from notes where text <> ''")}
        unread = {r[0] for r in self.db.execute("select k from mails where unread = 1")}
        return self.act_keys(), noted, tags, unread, dict(self.db.execute("select k, until from snoozed").fetchall())

    def decor(self, k, onem, sets):
        acts, noted, tags, unread, snz = sets
        u = snz.get(k, "")
        when = "" if not u else L("🕒 günü geldi", "🕒 due") if u <= self.today() else f"🕒 {u[8:10]}.{u[5:7]}"
        mark = onem + (" ⚑" if k in acts else "") + (" 📝" if k in noted else "")
        row_tags = (["star"] if "★" in onem else ["at"] if "@" in onem else []) + (["act"] if k in acts else []) + (["unread"] if k in unread else [])
        return mark.strip(), row_tags, "  ".join(x for x in (when, tags.get(k, "")) if x)

    def mark_rows(self):
        sets = self.decor_sets()
        for iid in self.tree.get_children():
            k = self.iid_key.get(iid)
            vals = list(self.tree.item(iid, "values"))
            onem = "".join(ch for ch in str(vals[0]) if ch in "★@")
            mark, row_tags, tg = self.decor(k, onem, sets)
            vals[0] = mark; vals[4] = tg
            self.tree.item(iid, values=vals, tags=row_tags)

    def sel_keys(self):
        ids = [int(i) for i in self.tree.selection()]
        if not ids:
            return []
        return [r[0] for r in self.db.execute(f"select k from mails where id in ({','.join('?' * len(ids))})", ids)]

    def changed(self):
        self.mark_rows(); self.refresh_nav()
        p = self.panels.get("actions")
        if p is not None and p.winfo_ismapped():
            p.load()

    def add_actions(self, add=True):
        keys = self.sel_keys()
        if not keys:
            return
        import datetime as dt
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        for k in keys:
            if add:
                self.db.execute("insert into actions (k, added) values (?, ?) on conflict(k) do update set done=0", (k, now))
            else:
                self.db.execute("update actions set done=1 where k=?", (k,))
        self.db.commit(); self.changed()
        self.count.config(text=L(f"{len(keys)} mail aksiyon listesine eklendi", f"{len(keys)} mail(s) added to actions") if add
                          else L("Aksiyon listesinden kaldırıldı", "Removed from actions"))

    # ---------------------------------------------------------- tek tek modu: liste gizlenir, mailler sirayla gelir
    def build_focus(self):
        self.focus_on = False
        f = self.fbar = ttk.Frame(self.mailf, padding=(10, 4, 10, 6))
        self.f_lab = ttk.Label(f, font=("Segoe UI", 12, "bold"), foreground="#12365E"); self.f_lab.pack(side="left", padx=(0, 14))
        ttk.Button(f, text=L("← Önceki", "← Previous"), command=lambda: self.focus_go(-1)).pack(side="left")
        ttk.Button(f, text=L("Sıradaki →", "Next →"), command=lambda: self.focus_go(1)).pack(side="left", padx=(6, 18))
        ttk.Button(f, text=L("Outlook'ta aç", "Open in Outlook"), command=self.open_in_outlook).pack(side="left")
        self.f_sn = ttk.Button(f, text=L("🕒 Ertele ▾", "🕒 Snooze ▾"), command=lambda: self.snooze_popup(self.f_sn)); self.f_sn.pack(side="left", padx=6)
        ttk.Button(f, text=L("⚑ Aksiyona ekle", "⚑ Add to actions"), command=lambda: self.add_actions()).pack(side="left")
        self.f_rm = ttk.Button(f, text=L("✕ Listeden çıkar", "✕ Remove from list"), command=self.remove_from_view); self.f_rm.pack(side="left", padx=6)
        ttk.Button(f, text=L("Bitir (Esc)", "Finish (Esc)"), command=self.focus_end).pack(side="right")
        self.root.bind("<Escape>", lambda e: self.focus_end())
        self.root.bind("<Alt-Right>", lambda e: self.focus_on and self.focus_go(1)); self.root.bind("<Alt-Left>", lambda e: self.focus_on and self.focus_go(-1))

    def focus_start(self):
        kids = self.tree.get_children()
        if self.focus_on or not kids:
            if not kids:
                self.count.config(text=L("Bu listede mail yok 🎉", "No mails in this list 🎉"))
            return
        self.focus_on = True
        self.pw.forget(self.lf); self.tb.pack_forget(); self.fbar.pack(fill="x", before=self.pw)
        self.f_rm.config(state="normal" if self.remove_label() and self.view != "ertelenen" else "disabled")
        cur = self.tree.selection()
        self.focus_show(kids.index(cur[0]) if len(cur) == 1 and self.view not in ("bekleyen", "gelmeyen") else 0)

    def focus_show(self, i):
        kids = self.tree.get_children()
        if i >= len(kids):
            self.focus_end(); self.count.config(text=L("Liste bitti 🎉", "You reached the end 🎉")); return
        i = max(0, i); self.focus_i = i
        self.tree.selection_set(kids[i]); self.tree.focus(kids[i]); self.tree.see(kids[i])
        self.f_lab.config(text=f"{i + 1} / {len(kids)}")

    def focus_go(self, step):
        kids, cur = self.tree.get_children(), self.tree.selection()
        self.focus_show((kids.index(cur[0]) if cur else self.focus_i) + step)

    def focus_after(self):
        """Ertelendi / cikarildi: listeden dusen mailin yerine siradaki gelir."""
        if self.focus_on:
            self.focus_show(self.focus_i)

    def focus_end(self):
        if self.focus_on:
            self.focus_on = False
            self.fbar.pack_forget(); self.tb.pack(fill="x", pady=(4, 2), before=self.lp); self.pw.insert(0, self.lf, weight=1)
            cur = self.tree.selection()
            if cur:
                self.root.after_idle(lambda: self.tree.exists(cur[0]) and self.tree.see(cur[0]))

    # ---------------------------------------------------------- takip maili
    _TR_WORDS = {"merhaba", "merhabalar", "selam", "bey", "hanim", "rica", "lutfen", "lütfen", "icin", "için", "ile", "bir", "bu", "olarak", "ederim", "saygilarimla", "tesekkurler", "teşekkürler"}

    def follow_up_text(self, k):
        rec, subj, body = self.db.execute("select received, subject, body from mails where k=?", (k,)).fetchone()
        d = f"{rec[8:10]}.{rec[5:7]}.{rec[:4]}"
        words = set(re.findall(r"\w+", ortak.norm(ortak.own_text(body) or subj)))
        if len(words & self._TR_WORDS) >= 2:
            return f"Merhaba,\n\n{d} tarihli aşağıdaki mailimle ilgili dönüşünüzü rica ederim.\n\nTeşekkürler."
        return f"Hello,\n\nI would like to kindly follow up on my email below, sent on {d}.\nCould you please let me know the current status?\n\nThank you."

    def follow_up(self):
        """Kendi mailime hatirlatma: hazir metinle Outlook'ta 'tumunu yanitla' penceresi acar. Gondermez."""
        keys = self.sel_keys()
        if len(keys) == 1 and self.is_mine(keys[0]):
            self.open_reply(keys[0], self.follow_up_text(keys[0]), True)
        else:
            self.count.config(text=L("Takip maili için kendi gönderdiğin bir maili seç (⏳ Cevap gelmeyen)", "Select one mail you sent (⏳ No reply yet) for a follow-up"))

    def is_mine(self, k):
        return bool(self.db.execute("select 1 from mails where k=? and ben=1", (k,)).fetchone())

    def open_card(self, sender):
        self.select_nav("people"); self.last_nav = "people"
        if "people" not in self.panels:
            self.panels["people"] = self.PeoplePanel(self.right)
        p = self.panels["people"]
        if not p.loaded:
            p.load()
        self.show_panel("people"); p.open_card(sender)

    # ---------------------------------------------------------- ertele
    def snooze_menu(self, parent):
        import datetime as dt
        t = dt.date.today(); m = tk.Menu(parent, tearoff=0); seen = set()
        for lab, d in ((L("Yarın", "Tomorrow"), t + dt.timedelta(days=1)), (L("Pazartesi", "Monday"), t + dt.timedelta(days=7 - t.weekday())),
                       (L("1 hafta sonra", "In 1 week"), t + dt.timedelta(days=7)), (L("1 ay sonra", "In 1 month"), t + dt.timedelta(days=30))):
            if d not in seen:
                seen.add(d); m.add_command(label=f"{lab}  ({d:%d.%m})", command=lambda d=d: self.snooze(f"{d:%Y-%m-%d}"))
        m.add_command(label=L("Tarih seç…", "Pick a date…"), command=self.snooze_date)
        keys = self.sel_keys()
        if keys and self.db.execute(f"select 1 from snoozed where k in ({','.join('?' * len(keys))})", keys).fetchone():
            m.add_separator(); m.add_command(label=L("↺ Ertelemeyi kaldır", "↺ Cancel snooze"), command=self.unsnooze)
        return m

    def snooze_popup(self, btn=None):
        btn = btn or self.sn_btn
        if self.sel_keys():
            m = self.snooze_menu(self.root)
            m.tk_popup(btn.winfo_rootx(), btn.winfo_rooty() + btn.winfo_height())

    def snooze_date(self):
        from tkinter import simpledialog
        s = simpledialog.askstring(L("Ertele", "Snooze"), L("Hangi gün geri gelsin? (gg.aa.yyyy)", "Which day should it come back? (dd.mm.yyyy)"), parent=self.root)
        if not s:
            return
        d = self.parse_day(s)
        if not d or d <= self.today():
            messagebox.showinfo("Inbox Radar", L("Bugünden sonraki bir tarihi 24.12.2026 gibi yaz", "Write a date after today like 24.12.2026")); return
        self.snooze(d)

    @staticmethod
    def parse_day(s):
        import datetime as dt
        for f in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return dt.datetime.strptime(s.strip(), f).strftime("%Y-%m-%d")
            except ValueError:
                pass
        return ""

    def snooze(self, until):
        import datetime as dt
        keys = self.sel_keys()
        if not keys:
            return
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        self.db.executemany("insert or replace into snoozed values (?, ?, ?)", [(k, until, now) for k in keys])
        self.db.executemany("delete from dismissed where k=?", [(k,) for k in keys]); self.db.commit()
        self.last_dismissed, self.last_snoozed = [], keys
        self.search(); self.refresh_nav()
        if self.view in ("bekleyen", "gelmeyen", "onem", "unread"):
            self.focus_after()
        elif self.focus_on:
            self.focus_go(1)
        d = f"{until[8:10]}.{until[5:7]}"
        self.count.config(text=L(f"{len(keys)} mail {d} gününe ertelendi  ·  Ctrl+Z: geri al", f"{len(keys)} mail(s) snoozed until {d}  ·  Ctrl+Z: undo"))

    def unsnooze(self, keys=None):
        keys = keys if keys is not None else self.sel_keys()
        self.db.executemany("delete from snoozed where k=?", [(k,) for k in keys]); self.db.commit()
        self.last_snoozed = []
        self.search(); self.refresh_nav()
        self.count.config(text=L(f"{len(keys)} mailin ertelemesi kaldırıldı", f"Snooze cancelled for {len(keys)} mail(s)"))

    def dismiss(self):
        import datetime as dt
        keys = self.sel_keys()
        self.db.executemany("delete from snoozed where k=?", [(k,) for k in keys]); self.last_snoozed = []
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        self.db.executemany("insert or ignore into dismissed values (?, ?)", [(k, now) for k in keys]); self.db.commit()
        self.last_dismissed = keys
        self.search(); self.refresh_nav()
        self.count.config(text=L(f"{len(keys)} mail listeden çıkarıldı  ·  Ctrl+Z: geri al  ·  hepsi solda ↺ altında",
                                 f"{len(keys)} mail(s) removed  ·  Ctrl+Z: undo  ·  all under ↺ on the left"))

    # ---------------------------------------------------------- "bana ozel degil"
    def onem_off(self, sender=None):
        """★/@ isaretini kaldirir: sender verilirse o gonderenin TUM mailleri, yoksa secili mailler."""
        import datetime as dt
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        if sender:
            key = ortak.sender_key(sender)
            self.db.execute("insert or replace into sender_off values (?, ?, ?)", (key, re.sub(r"\s*<.*>$", "", sender), now))
            self.db.execute("update mails set onem='' where gkey(sender) = ?", (key,))
            msg = L(f"“{plain_name(sender)}” artık bana özel sayılmayacak (yeni gelenler dahil)",
                    f"“{plain_name(sender)}” will no longer count as personal (new mails too)")
        else:
            keys = self.sel_keys()
            self.db.executemany("insert or replace into onem_off values (?, ?)", [(k, now) for k in keys])
            self.db.executemany("update mails set onem='' where k=?", [(k,) for k in keys])
            msg = L(f"{len(keys)} mail bana özel'den çıkarıldı", f"{len(keys)} mail(s) removed from personal")
        self.db.commit(); self.search(); self.refresh_nav()
        self.count.config(text=msg + L("  ·  geri almak için solda ↺ Çıkardıklarım", "  ·  undo: ↺ Removed by me on the left"))

    def onem_on(self, sender=None):
        """Bana ozel degil dediklerini geri verir; isaret arka planda yeniden hesaplanir."""
        if sender:
            key = ortak.sender_key(sender)
            self.db.execute("delete from sender_off where addr=?", (key,))
            self.db.execute("update mails set onem=null where gkey(sender) = ?", (key,))
        else:
            keys = self.sel_keys()
            self.db.executemany("delete from onem_off where k=?", [(k,) for k in keys])
            self.db.executemany("update mails set onem=null where k=?", [(k,) for k in keys])
        self.db.commit()
        self.count.config(text=L("Geri verildi, ★ yeniden hesaplanıyor…", "Restored, ★ being recalculated…"))
        self.start_onem()

    # ---------------------------------------------------------- "bu listeden cikar" (acik olan gorunume gore)
    def remove_label(self):
        v = self.view
        if v == "onem":
            return L("✕ Bu listeden çıkar (bana özel değil)", "✕ Remove from this list (not personal)")
        if v in ("bekleyen", "gelmeyen"):
            return L("✕ Bu listeden çıkar (cevap gerekmiyor)", "✕ Remove from this list (no reply needed)")
        if v == "notlu":
            return L("✕ Bu listeden çıkar (notu sil)", "✕ Remove from this list (delete note)")
        if v.startswith("tag:"):
            return L(f"✕ Bu listeden çıkar (“{v[4:]}” etiketini kaldır)", f"✕ Remove from this list (untag “{v[4:]}”)")
        if v == "ertelenen":
            return L("↺ Ertelemeyi kaldır (şimdi geri gelsin)", "↺ Cancel snooze (bring back now)")
        if v == "cikarilan":
            return L("↺ Geri getir (çıkardığım listeye dönsün)", "↺ Restore (back to its list)")
        return ""

    def remove_from_view(self, e=None):
        """Acik listeye gore dogru seyi yapar. Hicbir sey Outlook'ta degismez."""
        if isinstance(self.root.focus_get(), (tk.Text, tk.Entry, ttk.Entry)) and e is not None:
            return
        v, keys = self.view, self.sel_keys()
        if not keys:
            return
        self.root.after_idle(self.focus_after)
        if v == "onem":
            self.onem_off()
        elif v in ("bekleyen", "gelmeyen"):
            self.dismiss()
        elif v == "ertelenen":
            self.unsnooze(keys)
        elif v == "notlu":
            if messagebox.askyesno("Inbox Radar", L(f"{len(keys)} mailin notu silinsin mi?", f"Delete the note of {len(keys)} mail(s)?")):
                self.note_dirty = False
                self.db.executemany("delete from notes where k=?", [(k,) for k in keys]); self.db.commit()
                self.load_note(None); self.search(); self.refresh_nav()
        elif v.startswith("tag:"):
            self.tag_toggle(v[4:], False)
        elif v == "cikarilan":
            self.db.executemany("delete from dismissed where k=?", [(k,) for k in keys])
            off = [k for k in keys if self.db.execute("select 1 from onem_off where k=?", (k,)).fetchone()]
            self.db.commit()
            if off:
                self.onem_on()                 # secili mailler; isaret yeniden hesaplanir
            self.search(); self.refresh_nav()
            self.count.config(text=L(f"{len(keys)} mail geri getirildi", f"{len(keys)} mail(s) restored"))

    def undismiss(self, keys=None):
        """Cevap gerekmiyor dediklerini geri getirir (secili ya da son cikarilanlar)."""
        keys = keys if keys is not None else self.sel_keys()
        if not keys:
            return
        self.db.executemany("delete from dismissed where k=?", [(k,) for k in keys]); self.db.commit()
        self.last_dismissed = []
        self.search(); self.refresh_nav()
        self.count.config(text=L(f"{len(keys)} mail geri getirildi", f"{len(keys)} mail(s) restored"))

    def undo_key(self, e=None):
        if isinstance(self.root.focus_get(), (tk.Text, tk.Entry, ttk.Entry)):
            return                                  # yazi kutusunda Ctrl+Z normal geri alma
        if getattr(self, "last_snoozed", None):
            self.unsnooze(self.last_snoozed)
        elif getattr(self, "last_dismissed", None):
            self.undismiss(self.last_dismissed)

    # ---------------------------------------------------------- notlar
    def build_note(self, parent):
        top = ttk.Frame(parent); top.pack(fill="x", pady=(4, 2))
        ttk.Label(top, text=L("📝 Notum (bu maile)", "📝 My note (this mail)"), font=("Segoe UI", 10, "bold")).pack(side="left")
        self.note_info = ttk.Label(top, text="", foreground="#777"); self.note_info.pack(side="right")
        self.note_txt = tk.Text(parent, wrap="word", font=("Segoe UI", 10), height=8, padx=6, pady=4, undo=True, background="#FFFDF2")
        self.note_txt.pack(fill="both", expand=True)
        self.note_txt.bind("<<Modified>>", self.note_modified)
        self.note_txt.bind("<FocusOut>", lambda e: self.save_note())
        bf = ttk.Frame(parent); bf.pack(fill="x", pady=(4, 0))
        ttk.Button(bf, text=L("Kaydet", "Save"), command=self.save_note).pack(side="left")
        ttk.Button(bf, text=L("✉ Gönderene mail hazırla", "✉ Draft reply to sender"), command=lambda: self.note_to_mail(False)).pack(side="left", padx=4)
        ttk.Button(bf, text=L("✉ Tümüne", "✉ Reply all"), command=lambda: self.note_to_mail(True)).pack(side="left")
        self.note_k, self.note_dirty, self.note_loading = None, False, False

    def note_modified(self, e=None):
        if self.note_txt.edit_modified():
            if not self.note_loading:
                self.note_dirty = True; self.note_info.config(text=L("kaydedilmedi…", "not saved…"))
            self.note_txt.edit_modified(False)

    def load_note(self, k):
        self.save_note()
        self.note_k = k
        r = self.db.execute("select text, updated from notes where k=?", (k,)).fetchone() if k else None
        self.note_loading = True
        self.note_txt.delete("1.0", "end")
        if r:
            self.note_txt.insert("1.0", r[0] or "")
        self.note_txt.edit_reset(); self.note_txt.edit_modified(False)
        self.root.after(1, lambda: setattr(self, "note_loading", False))
        self.note_dirty = False
        self.note_info.config(text=(L("son: ", "saved: ") + r[1]) if r and r[1] else "")

    def save_note(self):
        if not getattr(self, "note_k", None) or not self.note_dirty:
            return
        import datetime as dt
        text = self.note_txt.get("1.0", "end").strip()
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        if text:
            self.db.execute("insert into notes (k, text, updated) values (?,?,?) on conflict(k) do update set text=excluded.text, updated=excluded.updated",
                            (self.note_k, text, now))
        else:
            self.db.execute("delete from notes where k=?", (self.note_k,))
        self.db.commit()
        self.note_dirty = False
        self.note_info.config(text=L("kaydedildi ", "saved ") + now[11:])
        self.changed()

    def edit_note_dialog(self, k):
        """Aksiyon listesinden: ayri kucuk pencerede not."""
        r = self.db.execute("select text from notes where k=?", (k,)).fetchone()
        w = tk.Toplevel(self.root); w.title(L("Not", "Note")); w.transient(self.root); w.geometry("520x300")
        t = tk.Text(w, wrap="word", font=("Segoe UI", 10), padx=6, pady=4); t.pack(fill="both", expand=True, padx=8, pady=8)
        t.insert("1.0", (r[0] if r else "") or "")
        def ok():
            import datetime as dt
            text = t.get("1.0", "end").strip()
            if text:
                self.db.execute("insert into notes (k, text, updated) values (?,?,?) on conflict(k) do update set text=excluded.text, updated=excluded.updated",
                                (k, text, dt.datetime.now().strftime("%Y-%m-%d %H:%M")))
            else:
                self.db.execute("delete from notes where k=?", (k,))
            self.db.commit(); w.destroy(); self.changed()
            if self.note_k == k:
                self.note_dirty = False; self.load_note(k)
        ttk.Button(w, text=L("Kaydet", "Save"), command=ok).pack(side="right", padx=8, pady=(0, 8))
        t.focus_set(); w.grab_set(); w.wait_window()

    def note_to_mail(self, reply_all):
        """Notu Outlook'ta YANIT penceresi olarak acar. Gondermez: Gonder'e kullanici basar."""
        self.save_note()
        if not self.note_k:
            return
        self.open_reply(self.note_k, self.note_txt.get("1.0", "end").strip(), reply_all)

    def open_reply(self, k, text, reply_all):
        r = self.db.execute("select entry_id, store_id from mails where k=?", (k,)).fetchone()
        try:
            import win32com.client, html
            it = win32com.client.GetActiveObject("Outlook.Application").GetNamespace("MAPI").GetItemFromID(r[0], r[1])
            rep = it.ReplyAll() if reply_all else it.Reply()
            note_html = "<div style='font-family:Calibri,Arial;font-size:11pt'>" + \
                        html.escape(text).replace("\n", "<br>") + "</div><br>"
            body = rep.HTMLBody or ""
            m = re.search(r"<body[^>]*>", body, re.I)
            rep.HTMLBody = body[:m.end()] + note_html + body[m.end():] if m else note_html + body
            rep.Display()
            self.count.config(text=L("Outlook'ta yanıt penceresi açıldı: kontrol et, Gönder'e sen bas",
                                     "Reply window opened in Outlook: check it and press Send yourself"))
        except Exception:
            messagebox.showinfo("Inbox Radar", L("Outlook'ta açılamadı. Outlook açık mı?", "Could not open in Outlook. Is Outlook running?"))

    # ---------------------------------------------------------- etiketler
    def all_tags(self):
        return [r[0] for r in self.db.execute("select distinct tag from tags order by tag collate nocase")]

    def tag_toggle(self, tag, on):
        keys = self.sel_keys()
        if on:
            self.db.executemany("insert or ignore into tags values (?, ?)", [(k, tag) for k in keys])
        else:
            self.db.executemany("delete from tags where k=? and tag=?", [(k, tag) for k in keys])
        self.db.commit(); self.changed()
        if self.view == f"tag:{tag}" and not on:
            self.search()

    def new_tag(self):
        from tkinter import simpledialog
        t = simpledialog.askstring(L("Yeni etiket", "New tag"), L("Etiket adı (ör. Hakediş):", "Tag name (e.g. Budget):"), parent=self.root)
        if t and t.strip():
            self.tag_toggle(t.strip(), True)

    def rename_tag(self, t):
        from tkinter import simpledialog
        n = simpledialog.askstring(L("Etiketi yeniden adlandır", "Rename tag"), L("Yeni ad:", "New name:"), initialvalue=t, parent=self.root)
        if n and n.strip() and n.strip() != t:
            self.db.execute("update or ignore tags set tag=? where tag=?", (n.strip(), t))
            self.db.execute("delete from tags where tag=?", (t,)); self.db.commit(); self.changed()

    def delete_tag(self, t):
        if messagebox.askyesno("Inbox Radar", L(f"“{t}” etiketi tüm maillerden kaldırılsın mı? (Mailler silinmez.)",
                                                      f"Remove tag “{t}” from all mails? (Mails are not deleted.)")):
            self.db.execute("delete from tags where tag=?", (t,)); self.db.commit()
            if self.view == f"tag:{t}":
                self.view = "all"; self.select_nav("all"); self.search()
            self.changed()

    # ---------------------------------------------------------- kayitli aramalar
    def save_search(self):
        import json
        from tkinter import simpledialog
        x = dict(self.x)                                  # sag tikla eklenen filtreler (sadece / haric / yazisma / kisi)
        snd = self.sender_map.get(self.f_sender.get())     # Gonderen kutusu
        if snd is not None:
            x["sender"] = snd
        texts = (self.q, self.f_from, self.f_to, self.f_subj, self.f_d1, self.f_d2)
        if not x and self.view == "all" and not any(v.get().strip() for v in texts):
            messagebox.showinfo("Inbox Radar", L("Kaydedilecek bir arama ya da filtre yok.", "There is no search or filter to save.")); return
        cur = self.last_nav[6:] if self.last_nav.startswith("saved:") else ""
        n = simpledialog.askstring(L("Aramayı kaydet", "Save search"), L("Ad:", "Name:"), parent=self.root, initialvalue=cur)
        if not n or not n.strip():
            return
        if n.strip() != cur and self.db.execute("select 1 from saved where name=?", (n.strip(),)).fetchone() and not messagebox.askyesno(
                "Inbox Radar", L(f"“{n.strip()}” zaten var. Üzerine yazılsın mı?", f"“{n.strip()}” already exists. Overwrite it?")):
            return
        data = {"q": self.q.get(), "from": self.f_from.get(), "to": self.f_to.get(), "subj": self.f_subj.get(),
                "preset": PRESET_KEY.get(self.f_preset.get(), "all"), "d1": self.f_d1.get(), "d2": self.f_d2.get(), "view": self.view, "x": x}
        self.db.execute("insert or replace into saved values (?, ?)", (n.strip(), json.dumps(data, ensure_ascii=False))); self.db.commit()
        self.refresh_nav()
        self.count.config(text=L(f"“{n.strip()}” kaydedildi (solda 💾 altında)", f"“{n.strip()}” saved (left, under 💾)"))

    def apply_saved(self, name):
        import json
        r = self.db.execute("select data from saved where name=?", (name,)).fetchone()
        if not r:
            return
        d = json.loads(r[0])
        self.saved_on = True
        self.x = d.get("x") or {}; self.update_xbar()
        self.f_sender.set(ALL)                             # onceki aramanin gondereni kalmasin
        self.view = d.get("view") or "all"
        for var, key in ((self.q, "q"), (self.f_from, "from"), (self.f_to, "to"), (self.f_subj, "subj"), (self.f_d1, "d1"), (self.f_d2, "d2")):
            var.set(d.get(key, ""))
        self.f_preset.set(PRESET_LABEL.get(d.get("preset", "all"), ALL))
        if d.get("preset") in ("today", "7", "30", "91", "year", "lastyear"):
            self.preset_changed()                          # "Son 7 gun" kaydedildigi gune degil, bugune gore
        if self.after_id:
            self.root.after_cancel(self.after_id); self.after_id = None
        self.search()

    def delete_saved(self, n):
        self.db.execute("delete from saved where name=?", (n,)); self.db.commit(); self.refresh_nav()

    # ---------------------------------------------------------- panellerden cagrilanlar
    def me_name(self):
        names = ortak.me_identity(self.db)[0]
        return names[0] if names else ""

    def to_mail_view(self):
        self.focus_end(); self.view = "all"; self.select_nav("all"); self.last_nav = "all"; self.show_panel("mail")

    def clear_inputs(self):
        for v in (self.q, self.f_from, self.f_subj, self.f_to, self.f_d1, self.f_d2):
            v.set("")
        self.f_preset.set(ALL); self.f_sender.set(ALL)
        if self.after_id:
            self.root.after_cancel(self.after_id); self.after_id = None

    def reveal_mail(self, k):
        r = self.db.execute("select id, subject from mails where k=?", (k,)).fetchone()
        if not r:
            return
        self.to_mail_view(); self.f_thread(r[1])
        iid = str(r[0])
        if self.tree.exists(iid):
            self.tree.selection_set(iid); self.tree.focus(iid); self.tree.see(iid)

    def open_topic(self, subj):
        """Gruplar ekraninda bu konudaki butun mailler (gelen + giden)."""
        self.select_nav("groups"); self.last_nav = "groups"
        self.show_panel("groups"); self.panels["groups"].set_topic(konu_kok(subj))

    def show_person(self, sender):
        self.to_mail_view(); self.clear_inputs()
        self.x = {}; self.f_only_sender(sender)

    # ---------------------------------------------------------- excel
    def export_list(self):
        q = getattr(self, "last_query", None)
        if not q:
            return
        base, w, args, order = q
        rows = self.db.execute(
            f"select m.received, coalesce(m.onem,''), m.sender, m.to_, m.cc, m.subject, m.folder, "
            f"(select text from notes n where n.k=m.k), (select group_concat(tag, ', ') from tags g where g.k=m.k) "
            f"{base}{w} order by {order} limit 50000", args).fetchall()
        ajanda.export_excel(self.root, L, L("Arama sonucu", "Search result"),
                            [L("Tarih", "Date"), "★", L("Kimden", "From"), L("Kime", "To"), "CC", L("Konu", "Subject"),
                             L("Klasör", "Folder"), L("Not", "Note"), L("Etiket", "Tags")], rows, self.me_name())

    SORT_SQL = {"onem": "m.onem", "tarih": "m.received", "kimden": "m.sender collate nocase",
                "konu": "m.subject collate nocase", "klasor": "m.folder collate nocase"}

    def sort_by(self, col):
        if self.sort_col == col:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col, self.sort_desc = col, (col == "tarih")
        self.update_headings()
        self.search()

    def update_headings(self):
        for c, t in self.titles.items():
            arrow = (" ▼" if self.sort_desc else " ▲") if c == self.sort_col else ""
            self.tree.heading(c, text=t + arrow)

    # ---------------------------------------------------------- filtreler
    def preset_changed(self):
        import datetime as dt
        t = dt.date.today()
        p = PRESET_KEY.get(self.f_preset.get(), "all")
        rng = {"all": ("", ""), "today": (t, t), "7": (t - dt.timedelta(days=7), t),
               "30": (t - dt.timedelta(days=30), t), "91": (t - dt.timedelta(days=91), t),
               "year": (dt.date(t.year, 1, 1), t),
               "lastyear": (dt.date(t.year - 1, 1, 1), dt.date(t.year - 1, 12, 31))}.get(p)
        if rng is None:          # "Aralık": kullanici kutulara kendisi yazar
            self.d1e.focus(); return
        self.f_d1.set(rng[0].strftime("%d.%m.%Y") if rng[0] else "")
        self.f_d2.set(rng[1].strftime("%d.%m.%Y") if rng[1] else "")

    @staticmethod
    def parse_date(s, end=False):
        """'2024', '07.2024', '2024-07', '21.07.2024', '2024-07-21' -> 'YYYY-MM-DD HH:MM' sinir degeri."""
        s = s.strip()
        if not s:
            return None
        m = re.fullmatch(r"(\d{1,2})[./](\d{1,2})[./](\d{4})", s) or None
        if m:
            y, mo, d = int(m.group(3)), int(m.group(2)), int(m.group(1))
        else:
            m = re.fullmatch(r"(\d{4})(?:-(\d{1,2}))?(?:-(\d{1,2}))?", s) or re.fullmatch(r"(\d{1,2})[./](\d{4})", s)
            if not m:
                return "hata"
            if len(m.groups()) == 2:          # 07.2024
                y, mo, d = int(m.group(2)), int(m.group(1)), None
            else:
                y, mo, d = int(m.group(1)), int(m.group(2)) if m.group(2) else None, int(m.group(3)) if m.group(3) else None
        if mo is None:
            return f"{y:04d}-12-31 23:59" if end else f"{y:04d}-01-01 00:00"
        if d is None:
            return f"{y:04d}-{mo:02d}-31 23:59" if end else f"{y:04d}-{mo:02d}-01 00:00"
        return f"{y:04d}-{mo:02d}-{d:02d} 23:59" if end else f"{y:04d}-{mo:02d}-{d:02d} 00:00"

    def quiet_changed(self):
        self.set_meta("quiet", "1" if self.quiet.get() else ""); self.search()

    def open_history(self, num):
        """Bu numaranin gectigi butun mailler, eskiden yeniye."""
        self.select_nav("docs"); self.last_nav = "docs"
        if "docs" not in self.panels:
            self.panels["docs"] = self.DocsPanel(self.right)
        self.panels["docs"].loaded = True        # genel liste yerine dogrudan bu numara yuklensin
        self.show_panel("docs"); self.panels["docs"].set_number(num)

    def open_chain(self, num):
        """Bu yazinin zinciri: neye cevap, ona kim cevap vermis."""
        self.select_nav("letters"); self.last_nav = "letters"
        if "letters" not in self.panels:
            self.panels["letters"] = self.LettersPanel(self.right)
        self.panels["letters"].show_number(num); self.show_panel("letters")

    def clear_filters(self):
        for v in (self.f_from, self.f_subj, self.f_to, self.f_d1, self.f_d2):
            v.set("")
        self.f_preset.set(ALL); self.f_sender.set(ALL)
        self.x = {}; self.update_xbar()
        self.search()

    def clear_extra(self):
        self.x = {}; self.update_xbar(); self.search()

    def update_xbar(self):
        parts = []
        if "sender" in self.x:
            parts.append(L("Sadece: ", "Only: ") + plain_name(self.x['sender']))
        if self.x.get("not_senders"):
            parts.append(L("Hariç: ", "Excluded: ") + ", ".join(plain_name(s) for s in self.x["not_senders"]))
        if "thread" in self.x:
            parts.append(L("Yazışma: ", "Thread: ") + self.x['thread_label'])
        if "person" in self.x:
            parts.append(L("Kişiyle tüm yazışmalar: ", "All mails with: ") + self.x['person'][0])
        if parts:
            self.xlabel.config(text="▸ " + "   ·   ".join(parts))
            self.xbar.pack(fill="x", after=self.xbar_anchor)
        else:
            self.xbar.pack_forget()

    def extra_where(self):
        where, args = [], []
        if "sender" in self.x:
            where.append("m.sender = ?"); args.append(self.x["sender"])
        for s in self.x.get("not_senders", []):
            where.append("m.sender <> ?"); args.append(s)
        if "thread" in self.x:
            where.append("konu_kok(m.subject) = ?"); args.append(self.x["thread"])
        if "person" in self.x:
            name, addr = self.x["person"]
            conds, a = ["m.sender = ?"], [self.x["person_sender"]]
            if addr:
                conds += ["m.sender like ?", "m.to_smtp like ?", "m.cc_smtp like ?"]; a += [f"%<{addr}>%", f"%{addr}%", f"%{addr}%"]
            if name:
                conds += ["m.to_ like ?", "m.cc like ?"]; a += [f"%{name}%", f"%{name}%"]
            where.append("(" + " or ".join(conds) + ")"); args += a
        return where, args

    # ---------------------------------------------------------- sag tik
    def row(self, iid):
        return self.db.execute("select id, received, sender, subject, entry_id, store_id from mails where id=?",
                               (int(iid),)).fetchone()

    def context_menu(self, ev):
        iid = self.tree.identify_row(ev.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
        self.tree.focus(iid)
        r = self.row(iid)
        if not r:
            return
        sender, subj, day = r[2], r[3], (r[1] or "")[:10]
        name = plain_name(sender)
        nsel = len(self.tree.selection())
        m = tk.Menu(self.root, tearoff=0)
        lab = self.remove_label()
        if lab:
            m.add_command(label=lab + (f" ({nsel})" if nsel > 1 else "") + "   Del", command=self.remove_from_view)
            m.add_separator()
        def sub(label):
            s = tk.Menu(m, tearoff=0); m.add_cascade(label=label, menu=s); return s
        # sik kullanilanlar ustte tek tikla
        k = self.db.execute("select k from mails where id=?", (int(iid),)).fetchone()[0]
        n = f" ({nsel})" if nsel > 1 else ""
        m.add_command(label=L("Outlook'ta aç", "Open in Outlook"), command=self.open_in_outlook)
        if k in self.act_keys():
            m.add_command(label=L("✓ Aksiyonlardan kaldır", "✓ Remove from actions") + n, command=lambda: self.add_actions(False))
        else:
            m.add_command(label=L("⚑ Aksiyona ekle", "⚑ Add to actions") + n, command=self.add_actions)
        m.add_command(label=L("📝 Not yaz", "📝 Write note"), command=lambda: self.note_txt.focus_set())
        m.add_cascade(label=L("🕒 Ertele", "🕒 Snooze") + n, menu=self.snooze_menu(m))
        # etiket
        keys = self.sel_keys()
        have = {r[0] for r in self.db.execute(f"select tag from tags where k in ({','.join('?' * len(keys))}) group by tag",
                                              keys).fetchall()} if keys else set()
        tm = sub(L("🏷 Etiket", "🏷 Tag") + n)
        for t in self.all_tags():
            tm.add_command(label=("✓ " if t in have else "    ") + t, command=lambda t=t, on=(t not in have): self.tag_toggle(t, on))
        if self.all_tags():
            tm.add_separator()
        tm.add_command(label=L("+ Yeni etiket…", "+ New tag…"), command=self.new_tag)
        if self.is_mine(k):
            m.add_command(label=L("✉ Takip maili hazırla", "✉ Prepare follow-up mail"), command=self.follow_up)
        m.add_separator()
        # filtre
        fm = sub(L("🔍 Filtrele", "🔍 Filter"))
        fm.add_command(label=L("Sadece: ", "Only: ") + name[:40], command=lambda: self.f_only_sender(sender))
        fm.add_command(label=L("Hariç tut: ", "Exclude: ") + name[:40], command=lambda: self.f_not_sender(sender))
        fm.add_command(label=L("Gelen + giden: ", "In + out: ") + name[:40], command=lambda: self.f_person(sender))
        fm.add_separator()
        fm.add_command(label=L("Bu yazışma", "This thread"), command=lambda: self.f_thread(subj))
        fm.add_command(label=L(f"Bu gün ({day})", f"This day ({day})"), command=lambda: self.f_day(day))
        for num in list(dict.fromkeys(x[0].upper() for x in ortak.NUM.finditer(subj or "")))[:3]:
            fm.add_command(label=L("Belge geçmişi: ", "Document history: ") + num, command=lambda num=num: self.open_history(num))
            if ortak.let_kind(num):
                fm.add_command(label=L("Yazışma zinciri: ", "Correspondence chain: ") + num, command=lambda num=num: self.open_chain(num))
        fm.add_command(label=L("Bu konu, Gruplar'da…", "This subject, in Groups…"), command=lambda: self.open_topic(subj))
        if not self.is_mine(k):
            m.add_command(label=L("👤 Kişi kartı", "👤 Person card"), command=lambda: self.open_card(sender))
        # AI
        am = sub(L("🤖 AI'a gönder", "🤖 Send to AI"))
        for sc in ("only", "chain", "thread"):
            am.add_command(label=ai.SCOPES()[sc] + "…", command=lambda sc=sc: self.open_ai(sc))
        if nsel > 1:
            am.add_command(label=L(f"Seçili {nsel} mail…", f"{nsel} selected mails…"), command=lambda: self.open_ai("sel"))
        # bana ozel
        onem_v, snd = self.db.execute("select coalesce(onem,''), sender from mails where k=?", (k,)).fetchone()
        nm = plain_name(snd)[:40]
        off_k = self.db.execute("select 1 from onem_off where k=?", (k,)).fetchone()
        off_s = self.db.execute("select 1 from sender_off where addr=?", (ortak.sender_key(snd),)).fetchone()
        opts = []
        if onem_v:
            opts.append((L("☆ Bu mail özel değil", "☆ This mail is not personal"), self.onem_off))
        if off_k:
            opts.append((L("★ Bu maili tekrar özel say", "★ Count this mail as personal again"), self.onem_on))
        if off_s:
            opts.append((L("★ Tekrar özel say: ", "★ Personal again: ") + nm, lambda: self.onem_on(snd)))
        elif snd and not self.db.execute("select 1 from mails where k=? and ben=1", (k,)).fetchone():
            opts.append((L("☆ Hiçbir maili özel değil: ", "☆ Never personal: ") + nm, lambda: self.onem_off(snd)))
        if opts:
            om = sub(L("★ Bana özel", "★ Personal"))
            for lab, cmd in opts:
                om.add_command(label=lab, command=cmd)
        cm = sub(L("📋 Kopyala", "📋 Copy"))
        cm.add_command(label=L("Gönderenin adresi", "Sender address"), command=lambda: self.copy(ortak.smtp_of(sender) or sender))
        cm.add_command(label=L("Konu", "Subject"), command=lambda: self.copy(subj))
        self.last_menu = m
        try:
            m.tk_popup(ev.x_root, ev.y_root)
        finally:
            m.grab_release()

    def copy(self, text):
        self.root.clipboard_clear(); self.root.clipboard_append(text or "")
        self.count.config(text=L("Panoya kopyalandı", "Copied to clipboard"))

    def f_only_sender(self, sender):
        self.x.pop("person", None); self.x["sender"] = sender
        self.update_xbar(); self.search()

    def f_not_sender(self, sender):
        self.x.pop("sender", None)
        self.x.setdefault("not_senders", []).append(sender)
        self.update_xbar(); self.search()

    def f_person(self, sender):
        self.x.pop("sender", None)
        self.x["person"] = (plain_name(sender), ortak.smtp_of(sender)); self.x["person_sender"] = sender
        self.update_xbar(); self.search()

    def f_thread(self, subj):
        # yazisma zincirinin tamami: metin aramasi ve diger filtreler devre disi, eskiden yeniye
        self.x = {"thread": konu_kok(subj), "thread_label": konu_kok(subj)[:70]}
        for v in (self.q, self.f_from, self.f_subj, self.f_to, self.f_d1, self.f_d2):
            v.set("")
        self.f_preset.set(ALL); self.f_sender.set(ALL)
        self.sort_col, self.sort_desc = "tarih", False
        self.update_headings(); self.update_xbar()
        if self.after_id:
            self.root.after_cancel(self.after_id); self.after_id = None
        self.search()

    def f_day(self, day):
        y, mo, d = day.split("-")
        self.f_preset.set(PRESET_LABEL["range"])
        self.f_d1.set(f"{d}.{mo}.{y}"); self.f_d2.set(f"{d}.{mo}.{y}")

    # ---------------------------------------------------------- AI
    def thread_ids(self, iid):
        r = self.row(iid)
        return [x[0] for x in self.db.execute(
            "select id from mails where konu_kok(subject) = ? order by received", (konu_kok(r[3]),))]

    def ai_rows(self, scope, cur, sel):
        if scope == "thread":
            ids = self.thread_ids(cur)
        elif scope in ("only", "chain"):
            ids = [int(cur)]
        else:
            ids = [int(i) for i in sel]
        rows = self.db.execute(
            f"select id, received, sender, to_, cc, subject, attachments, body, entry_id, store_id from mails "
            f"where id in ({','.join('?' * len(ids))}) order by received", ids).fetchall()
        seen, uniq = set(), []          # ayni mailin farkli klasorlerdeki kopyalari bir kez
        for r in rows:
            k = (r[1], r[2], r[5])
            if k not in seen:
                seen.add(k); uniq.append(r)
        return uniq

    def open_ai(self, scope):
        sel = self.tree.selection()
        if not sel:
            self.count.config(text=L("Önce listeden bir mail seç", "Select a mail first")); return
        cur = self.tree.focus() if self.tree.focus() in sel else sel[0]
        p = ai.Preview(self.root, lambda sc: self.ai_rows(sc, cur, sel), scope,
                       on_done=lambda msg: self.count.config(text=msg))
        p.on_send = self.ai_send

    # ---------------------------------------------------------- AI: masaustu uygulamasina gonder + cevabi yakala
    def ai_send(self, info):
        """Onaylanan gonderimi kaydeder, arka planda uygulamaya yapistirir; bitince panoyu 30 dk cevap icin izler."""
        import threading, datetime as dt
        rows = info["rows"]
        ids = [r[0] for r in rows]
        k = self.db.execute("select k from mails where id=?", (ids[-1],)).fetchone()
        subj = rows[-1][5] if len(rows) == 1 else f"{rows[-1][5]}  (+{len(rows) - 1})"
        cur = self.db.execute(
            "insert into ai_log (at, k, ids, subject, app, request, scope, sent, files, status) values (?,?,?,?,?,?,?,?,?,?)",
            (dt.datetime.now().strftime("%Y-%m-%d %H:%M"), k[0] if k else "", ",".join(map(str, ids)), subj, info["app"],
             info["request"], info["scope"], info["text"], ", ".join(os.path.basename(f) for f in info["files"]), "gönderiliyor"))
        self.db.commit()
        log_id = cur.lastrowid
        self.ai_watch = None
        self.refresh_nav()
        say = lambda m: self.root.after(0, lambda: self.count.config(text=m))
        def work():
            try:
                ok, msg = ai.send_to_app(info["app"], info["launch"], info["text"], info["files"], status=say, new_chat=info.get("new_chat"))
            except Exception as e:
                ok, msg = False, str(e)[:120]
            self.root.after(0, lambda: self.ai_sent(log_id, ok, msg, info["text"]))
        threading.Thread(target=work, daemon=True).start()

    def ai_sent(self, log_id, ok, msg, text):
        import time
        self.db.execute("update ai_log set status=? where id=?", ("gönderildi" if ok else msg, log_id)); self.db.commit()
        if ok:
            self.ai_watch = {"id": log_id, "seq": ai.clipboard_seq(), "until": time.time() + 1800, "sent": text.strip()}
            msg += L(" · cevabı AI uygulamasında “Kopyala” ile al, buraya kaydedilir", " · copy the answer in the AI app, it will be saved here")
            self.root.after(800, self.ai_poll)
        self.count.config(text=msg)
        self.refresh_ai_panel(log_id)

    def ai_poll(self):
        import time
        w = self.ai_watch
        if not w:
            return
        if time.time() > w["until"]:
            self.ai_watch = None; return
        seq = ai.clipboard_seq()
        if seq != w["seq"]:
            w["seq"] = seq
            text = ai.clipboard_text()
            if text and text.strip() and text.strip() != w["sent"] and len(text.strip()) > 1:
                subj = (self.db.execute("select subject from ai_log where id=?", (w["id"],)).fetchone() or [""])[0]
                self.root.deiconify(); self.root.lift(); self.root.attributes("-topmost", True)
                ans = messagebox.askyesnocancel(L("AI cevabı mı?", "AI answer?"), L(
                    f"Panoya kopyalanan metin şu gönderimin cevabı mı?\n“{subj}”\n\n{text.strip()[:500]}\n\n"
                    "Evet: kaydet · Hayır: bu değil, beklemeye devam · İptal: beklemeyi bırak",
                    f"Is the copied text the answer to this?\n“{subj}”\n\n{text.strip()[:500]}\n\n"
                    "Yes: save · No: not this one, keep waiting · Cancel: stop waiting"), parent=self.root)
                self.root.attributes("-topmost", False)
                if ans is None:
                    self.ai_watch = None; return
                if ans:
                    self.ai_save_answer(w["id"], text)
                    self.ai_watch = None; return
        self.root.after(800, self.ai_poll)

    def ai_save_answer(self, log_id, text):
        import datetime as dt
        self.db.execute("update ai_log set answer=?, answer_at=?, status='cevap' where id=?",
                        (text.strip(), dt.datetime.now().strftime("%Y-%m-%d %H:%M"), log_id)); self.db.commit()
        self.count.config(text=L("🤖 AI cevabı kaydedildi (sol: AI geçmişi)", "🤖 AI answer saved (left: AI history)"))
        self.refresh_ai_panel(log_id)
        if self.tree.selection():
            self.show()

    def refresh_ai_panel(self, log_id=None):
        self.refresh_nav()
        p = self.panels.get("aihist")
        if p is not None and p.winfo_ismapped():
            p.load(select_id=log_id)

    def open_ai_hist(self, k):
        self.select_nav("aihist"); self.last_nav = "aihist"
        self.show_panel("aihist")
        self.panels["aihist"].load(select_k=k)

    def search(self, keep_senders=False):
        q = self.q.get().strip()
        where, args, parts, short = [], [], [], []
        for mt in re.finditer(r'(?i)\bnot:(?:"([^"]*)"|(\S+))', q):      # not:kelime -> notlarimda ara
            term = mt.group(1) if mt.group(1) is not None else mt.group(2)
            where.append("m.k in (select k from notes where kucuk(text) like ?)")
            args.append("%" + term.replace("I", "ı").replace("İ", "i").casefold() + "%")
        q = re.sub(r'(?i)\bnot:(?:"[^"]*"|\S+)', " ", q).strip()
        if q:
            e, s = ortak.to_fts_query(q); short += s
            if e:
                parts.append("(" + e + ")")
        for txt, field in ((self.f_from.get(), "sender"), (self.f_subj.get(), "subject"), (self.f_to.get(), "recipients")):
            if txt.strip():
                e, s = ortak.to_fts_query(txt, field=field); short += s     # virgul = VEYA burada da gecerli
                if e:
                    parts.append("(" + e + ")")
        fts = " AND ".join(parts)
        has_text = bool(q or self.f_from.get().strip() or self.f_subj.get().strip() or self.f_to.get().strip())
        if q and "thread" in self.x:          # yeni arama yazilinca yazisma filtresi kalkar
            self.x.pop("thread", None); self.x.pop("thread_label", None); self.update_xbar()
        if has_text and not fts:
            self.tree.delete(*self.tree.get_children()); self.txt.delete("1.0", "end")
            self.count.config(text=L("En az 3 harf yaz", "Type at least 3 letters") if short else L("Aranacak kelime yok", "Nothing to search"))
            return
        if getattr(self, "hidden_stores", None):
            where.append(f"m.store not in ({','.join('?' * len(self.hidden_stores))})"); args += sorted(self.hidden_stores)
        d1, d2 = self.parse_date(self.f_d1.get()), self.parse_date(self.f_d2.get(), end=True)
        if "hata" in (d1, d2):
            self.tree.delete(*self.tree.get_children()); self.txt.delete("1.0", "end")
            self.count.config(text=L("Tarihi 21.07.2024, 07.2024 ya da 2024 gibi yaz", "Write the date like 21.07.2024, 07.2024 or 2024")); return
        if d1:
            where.append("m.received >= ?"); args.append(d1)
        if d2:
            where.append("m.received <= ?"); args.append(d2)
        xw, xa = self.extra_where()
        where += xw; args += xa
        hush = self.quiet.get() and self.view in ("all", "unread") and not (self.q.get().strip() or fts or d1 or d2 or self.x)
        if hush:
            where.append("(m.onem <> '' or coalesce(m.ben, 0) = 1 or not sessiz(m.sender))")
        if fts:
            base = "from mails m join (select rowid from mails_fts where mails_fts match ?) f on f.rowid = m.id"
            args = [fts] + args
        else:
            base = "from mails m"
        w_nosender = (" where " + " and ".join(where)) if where else ""
        # Excel filtresi gibi: bu sonuclardaki gondericiler, mail sayisiyla
        if not keep_senders:
            try:
                grp = self.db.execute(f"select m.sender, count(*) c {base}{w_nosender} group by m.sender order by c desc limit 300",
                                      args).fetchall()
            except Exception:
                grp = []
            prev_sender = self.sender_map.get(self.f_sender.get())
            self.sender_map = {ALL: None}
            for snd, c in grp:
                label = f"{re.sub(r'\s*<.*>$', '', snd or '') or '-'} ({c})"
                while label in self.sender_map:
                    label += " "
                self.sender_map[label] = snd
            self.sender_cb["values"] = list(self.sender_map)
            # secili gonderen yeni sonuclarda da varsa secili kalsin (sayisi guncellenir)
            label = next((l for l, s in self.sender_map.items() if s is not None and s == prev_sender), ALL)
            self.f_sender.set(label)
        snd = self.sender_map.get(self.f_sender.get())
        if snd is not None:
            where.append("m.sender = ?"); args.append(snd)
        vw, va = self.view_where()
        where += [f"({c})" for c in vw]; args += va
        w = (" where " + " and ".join(where)) if where else ""
        try:
            total = self.db.execute(f"select count(*) {base}{w}", args).fetchone()[0]
            rows = self.db.execute(
                f"select m.id, m.received, m.sender, m.subject, m.folder, coalesce(m.onem, ''), m.k {base}{w} "
                f"order by {self.SORT_SQL[self.sort_col]} {'desc' if self.sort_desc else 'asc'}, m.received desc limit {LIMIT}",
                args).fetchall()
            self.last_query = (base, w, args, f"{self.SORT_SQL[self.sort_col]} {'desc' if self.sort_desc else 'asc'}, m.received desc")
        except Exception as e:
            self.count.config(text=L("Arama hatası: ", "Search error: ") + str(e)); return
        prev = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        sets = self.decor_sets(); self.iid_key = {}
        for r in rows:
            sender = re.sub(r"\s*<.*>$", "", r[2] or "")
            mark, tags, tg = self.decor(r[6], r[5], sets)
            self.tree.insert("", "end", iid=str(r[0]), values=(mark, r[1], sender, r[3], tg, r[4]), tags=tags)
            self.iid_key[str(r[0])] = r[6]
        shown = L(f" (ilk {LIMIT})", f" (first {LIMIT})") if total > LIMIT else ""
        skipped = (L("  · atlandı (3 harften kısa): ", "  · skipped (under 3 letters): ") + ", ".join(short)) if short else ""
        self.count.config(text=f"{total:,}".replace(",", ".") + L(" sonuç", " results") + shown + skipped
                          + (L("  ·  sessiz: sistem mailleri gizli", "  ·  quiet: system mails hidden") if hush else ""))
        kids = self.tree.get_children()
        if prev and self.tree.exists(prev[0]):
            self.tree.selection_set(prev[0])
            if self.focus_on:                    # tek tek bakarken yeni mail geldi: sira kaymasin
                self.focus_i = kids.index(prev[0]); self.f_lab.config(text=f"{self.focus_i + 1} / {len(kids)}")
        elif kids:
            self.tree.selection_set(kids[0])
        else:
            self.txt.delete("1.0", "end")

    def show(self):
        sel = self.tree.selection()
        if not sel:
            return
        iid = self.tree.focus() if self.tree.focus() in sel else sel[0]
        r = self.db.execute("select received, sender, to_, cc, subject, attachments, store, folder, body, k from mails where id=?",
                            (int(iid),)).fetchone()
        if not r:
            return
        if getattr(self, "note_k", None) != r[9] or self.root.focus_get() is not self.note_txt:      # not yazarken imlec kaymasin
            self.load_note(r[9])
        self.shown_k = r[9]
        self.fu_btn.config(state="normal" if self.is_mine(r[9]) else "disabled")
        if getattr(self, "shown_iid", None) != iid:
            self.shown_iid, self.open_lists, self.closed = iid, set(), set()     # yeni mail: listeler yine katli
        query = " ".join((self.q.get(), self.f_from.get(), self.f_subj.get(), self.f_to.get()))
        if getattr(self, "shown_query", None) != query:
            self.shown_query, self.closed = query, set()     # yeni arama: katli yerde sonuc saklanmasin
        rx = highlight_regex(query)
        self.want_tables(r[9], iid)
        tables = self.tables.get(r[9])
        self.txt.delete("1.0", "end"); self.table_chars, self.table_drawn = 0, self.table_width()
        def write(text):
            """Mail yazisi; icindeki tablolar satir sutun olarak cizilir."""
            for x in ortak.place_tables(text, tables):
                if isinstance(x, str):
                    self.txt.insert("end", x + "\n"); continue
                rows, links = x
                self.txt.insert("end", "\n")
                drawn = ortak.draw_table(rows, self.table_width())
                self.table_chars = max(self.table_chars, max(map(len, drawn.split("\n"))))
                self.txt.insert("end", drawn + "\n", "table")
                self.txt.insert("end", "".join(u + "\n" for u in links) + "\n")
        def line(label, value, bold=False):
            self.txt.insert("end", label + ": ", "head")
            self.txt.insert("end", (value or "") + "\n", "head" if bold else "headv")
        def people(label, value, key):
            """Uzun Kime/CC listesi: ilk 5 kisi + tiklanabilir '+N kisi daha'."""
            parts = [p.strip() for p in (value or "").split(";") if p.strip()]
            if len(parts) <= 6 or key in self.open_lists or self.f_to.get().strip() or (rx and rx.search("; ".join(parts[5:]))):
                line(label, "; ".join(parts)); return
            self.txt.insert("end", label + ": ", "head")
            self.txt.insert("end", "; ".join(parts[:5]) + "  ", "headv")
            self.txt.insert("end", L(f"+{len(parts) - 5} kişi daha ▸", f"+{len(parts) - 5} more ▸"), ("more", "more_" + key))
            self.txt.tag_bind("more_" + key, "<Button-1>", lambda e: self.reshow(self.open_lists.add, key))
            self.txt.insert("end", "\n")
        def fold(tail, n):
            """Katlanan imza/gizlilik yazisi: tiklayinca acilir."""
            if tail:
                c = sum(1 for l in tail.splitlines() if l.strip())
                self.txt.insert("end", L(f"··· imza ve gizlilik notu ({c} satır) ▸", f"··· signature and disclaimer ({c} lines) ▸"), ("tail", f"tail_{n}"))
                self.txt.tag_bind(f"tail_{n}", "<Button-1>", lambda e: self.reshow(self.open_lists.add, f"tail{n}"))
                self.txt.insert("end", "\n")
        line(L("Konu", "Subject"), r[4], bold=True)
        line(L("Kimden", "From"), r[1], bold=True)
        people(L("Kime", "To"), r[2], "to")
        if r[3]:
            people("CC", r[3], "cc")
        line(L("Tarih", "Date"), r[0])
        line(L("Klasör", "Folder"), r[7])
        if r[5]:
            line(L("Ekler", "Attachments"), r[5])
        n_ai = self.db.execute("select count(*), sum(answer <> '') from ai_log where k=? or instr(','||ids||',', ?)",
                               (r[9], f",{iid},")).fetchone()
        if n_ai[0]:
            self.txt.insert("end", "🤖 ", "head")
            self.txt.insert("end", L(f"AI'a gönderildi ({n_ai[0]}), {n_ai[1] or 0} cevap var ▸", f"Sent to AI ({n_ai[0]}), {n_ai[1] or 0} answer(s) ▸"), ("more", "ailink"))
            self.txt.insert("end", "\n")
        self.txt.insert("end", "─" * 90 + "\n")
        for n, (head, text) in enumerate(ortak.split_thread(r[8])):
            text, outside = ortak.cut_banner(text)   # sirketin ekledigi uzun uyari yerine kisa isaret
            text = ortak.tidy_blank(text)            # Outlook duz yaziya cevirirken bos satirlari katliyor
            mark = L("⚠ Dış mail", "⚠ External mail")
            text, tail = ortak.fold_tail(text, ai.CLOSING, ai.QHEAD)
            if tail and (f"tail{n}" in self.open_lists or (rx and rx.search(tail))):
                text, tail = text + "\n" + tail, ""
            if head is None:
                if outside:
                    self.txt.insert("end", mark + "\n\n", "outside")
                write(text); fold(tail, n); continue
            val = {k: re.sub(r"\s*<mailto:[^>]*>\s*", "", v) for k, _, v in head}
            shut = n in self.closed
            self.txt.insert("end", "─" * 90 + "\n", "rule")
            self.txt.insert("end", f"{'▸' if shut else '▾'} {val['from']}  ·  {val['date']}{'  ·  ' + mark if outside else ''}\n", ("sub", f"sub_{n}"))
            self.txt.tag_bind(f"sub_{n}", "<Button-1>",
                              lambda e, n=n: self.reshow(self.closed.symmetric_difference_update, {n}))
            if shut:
                continue
            for k, lab, v in head:
                if k in ("to", "cc"):
                    people(lab, val[k], f"{k}{n}")
                elif k not in ("from", "date"):
                    line(lab, v)
            write(text); fold(tail, n)
        self.table_bar()
        # belge/transmittal numaralari tiklanabilir: gecmisi acar
        for ln, l in enumerate(self.txt.get("1.0", "end").splitlines()[:3000], 1):
            for mt in ortak.NUM.finditer(l):
                if l[max(0, mt.start() - 1):mt.start()] not in ("/", "=", "%", "@", "&", "\\"):
                    self.txt.tag_add("doc", f"{ln}.{mt.start()}", f"{ln}.{mt.end()}")
        if rx:
            text = self.txt.get("1.0", "end")
            first = None
            for mt in rx.finditer(text):
                a, b = f"1.0+{mt.start()}c", f"1.0+{mt.end()}c"
                self.txt.tag_add("hl", a, b)
                first = first or a
            if first:
                self.txt.see(first)

    # ---------------------------------------------------------- mail icindeki tablolar
    def table_width(self):
        from tkinter import font
        return max(40, (max(self.txt.winfo_width(), 300) - 24) // font.Font(font=("Consolas", 10)).measure("0"))

    def table_resize(self, e):
        """Pencere genisligi degisti: tablolar yeni genislige gore yeniden cizilir."""
        if getattr(self, "table_chars", 0) and self.table_width() != self.table_drawn:
            if getattr(self, "resize_job", None):
                self.root.after_cancel(self.resize_job)
            def again():
                self.resize_job = None
                if self.table_chars and self.table_width() != self.table_drawn and self.tree.selection() and not self.txt.tag_ranges("sel"):
                    self.reshow(lambda a: None, None)
            self.resize_job = self.root.after(300, again)

    def table_bar(self):
        """Yatay kaydirma cubugu sadece ekrana sigmayan tablo varken gorunur."""
        need = getattr(self, "table_chars", 0) > self.table_width()
        if need and not self.txt_sbx.winfo_manager():
            self.txt_sbx.pack(side="bottom", fill="x", before=self.txt)
        elif not need and self.txt_sbx.winfo_manager():
            self.txt_sbx.pack_forget()

    def want_tables(self, k, iid):
        """Duz yazida satir/sutun bilgisi yok: tablolar mailin aslindan arka planda OKUNUR (mail degismez).
        Outlook kapaliysa ya da mail tasinmissa yazi oldugu gibi kalir."""
        if self.table_job:
            self.root.after_cancel(self.table_job); self.table_job = None
        if k not in self.tables:
            self.table_job = self.root.after(200, self.read_tables, k, iid)      # listede hizla gezerken bosuna okuma

    def read_tables(self, k, iid):
        self.table_job = None
        row = self.db.execute("select entry_id, store_id from mails where k=?", (k,)).fetchone()
        if not row:
            return
        if self.table_q is None:
            self.table_q, self.table_done = queue.Queue(), queue.Queue()
            threading.Thread(target=table_worker, args=(self.table_q, self.table_done), daemon=True).start()
        self.table_q.put((k, *row)); self.wait_tables(k, iid, 0)

    def wait_tables(self, k, iid, n):
        while not self.table_done.empty():
            key, found = self.table_done.get()
            if found is not None:
                if len(self.tables) > 300:
                    self.tables.clear()
                self.tables[key] = found
        if getattr(self, "shown_k", None) != k:
            return
        if k not in self.tables:
            if n < 100:
                self.root.after(100, self.wait_tables, k, iid, n + 1)
            return
        if self.tables[k] and self.shown_iid == iid and iid in self.tree.selection() and not self.txt.tag_ranges("sel"):
            top = self.txt.index("@0,0"); self.show()
            if top != "1.0" and not self.txt.tag_ranges("hl"):
                self.txt.yview(top)

    def doc_click(self, e):
        if self.txt.tag_ranges("sel"):                # yazi seciyordu, tiklama degil
            return
        r = self.txt.tag_prevrange("doc", self.txt.index(f"@{e.x},{e.y}") + "+1c")
        if r:
            self.open_history(self.txt.get(*r).upper())

    def reshow(self, change, arg):
        """Katla/ac tiklamasi: maili yeniden yazar, kaydirma yeri degismez."""
        top = self.txt.index("@0,0")
        change(arg); self.show(); self.txt.yview(top)

    def open_in_outlook(self):
        sel = self.tree.selection()
        if not sel:
            return
        iid = self.tree.focus() if self.tree.focus() in sel else sel[0]
        eid, sid = self.db.execute("select entry_id, store_id from mails where id=?", (int(iid),)).fetchone()
        try:
            import win32com.client
            app = win32com.client.GetActiveObject("Outlook.Application")
            app.GetNamespace("MAPI").GetItemFromID(eid, sid).Display()
        except Exception:
            messagebox.showinfo("Inbox Radar",
                                L("Mail Outlook'ta açılamadı. Outlook açık mı?\nMail Outlook'ta silinmiş ya da taşınmış da olabilir.",
                                  "Could not open the mail in Outlook. Is Outlook running?\nThe mail may have been deleted or moved."))

    # ---------------------------------------------------------- dil
    def change_language(self):
        ai.set_ui_lang(self.ui_lang.get())
        # pencereyi yeni dille yeniden ac
        subprocess.Popen(own_cmd(), cwd=DATA, creationflags=NO_WINDOW)
        self.root.after(300, self.root.destroy)

    # ---------------------------------------------------------- guncelleme
    def change_mode(self):
        m = self.mode.get()
        self.set_meta("mode", m)
        if m == "anlik":
            set_startup(True)
            start_listener()
            self.status.config(text=L("Anlık mod açıldı: arka planda dinliyor", "Live mode on: listening in background"))
        else:
            set_startup(False)
            self.status.config(text=L("Elle mod: arka plan 30 sn içinde kapanır", "Manual mode: background stops within 30 s"))

    def update_now(self):
        if self.update_proc and self.update_proc.poll() is None:
            return
        self.btn.config(text=L("■ Güncellemeyi durdur", "■ Stop update"), command=self.stop_update)
        self.update_proc = subprocess.Popen(own_cmd("--once", listener=True), cwd=DATA, creationflags=NO_WINDOW)
        self.root.after(1500, self.watch_update)

    def stop_update(self):
        """Elle baslatilan guncellemeyi durdurur. Eklenen mailler kalir; sonraki guncelleme kaldigi yerden devam eder."""
        p = self.update_proc
        if p and p.poll() is None:
            # exe tek dosya oldugunda alt islem de olur: hepsini birlikte kapat
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(p.pid)], creationflags=NO_WINDOW,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            self.set_meta("status", L("güncelleme durduruldu (eklenenler kaldı)", "update stopped (added mails kept)"))

    def on_close(self):
        self.save_note()
        if self.update_proc and self.update_proc.poll() is None:
            ans = messagebox.askyesnocancel("Inbox Radar", L(
                "Güncelleme hâlâ sürüyor.\nEvet: durdur ve kapat\nHayır: arka planda bitsin, pencereyi kapat",
                "An update is still running.\nYes: stop it and close\nNo: let it finish in the background, close the window"))
            if ans is None:
                return
            if ans:
                self.stop_update()
        self.root.destroy()

    def watch_update(self):
        if self.update_proc.poll() is None:
            self.refresh_status(once=True)
            self.root.after(1500, self.watch_update); return
        self.btn.config(state="normal", text=L("Şimdi güncelle", "Update now"), command=self.update_now)
        self.load_stores(); self.search(); self.refresh_status(once=True)

    def refresh_status(self, once=False):
        st = self.meta("status", "")
        lu = self.meta("last_update", "")
        n = self.db.execute("select count(*) from mails").fetchone()[0]
        # tarihler duzeltildiyse, gonderilmis klasoru ogrenildiyse ya da ilk tarama bittiyse de liste tazelensin
        seen = (n, self.meta("dates_fixed", ""), self.meta("sent_folders", ""), self.meta("full_done", ""))
        if not once and getattr(self, "last_n", None) not in (None, seen):
            self.load_stores(); self.search()   # yeni mail geldi: listeyi tazele
            self.start_onem(); self.refresh_nav(); self.refresh_today()
        self.last_n = seen
        rev = self.meta("unread_rev", "")
        if not once and getattr(self, "last_rev", rev) != rev:      # Outlook'ta okundu/okunmadi degisti
            if self.view == "unread" and self.panels["mail"].winfo_ismapped():
                self.search()
            else:
                self.mark_rows()
            self.refresh_nav()
        self.last_rev = rev
        self.status.config(text=f"{st}   |   " + L("toplam", "total") + f" {n:,} mail".replace(",", ".") +
                           ((L("   |   son güncelleme ", "   |   last update ") + lu) if lu else ""))
        if not once:
            self.root.after(5000, self.refresh_status)


if __name__ == "__main__":
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    App(root)
    root.mainloop()
