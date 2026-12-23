# Inbox Radar - Ajanda
#
# Arama penceresinin sagindaki paneller (soldaki agactan secilir):
#  - Aksiyonlar: aksiyon alinacak mailler. Sag tik -> "Aksiyon listesine ekle" ya da Outlook'ta bayrakli mailler.
#    Is bitince "Bitti" -> listeden kalkar. Sadece bu programin veritabaninda durur; Outlook'taki bayraklara DOKUNMAZ.
#  - Kisiler: yazistigim kisiler; cift tik -> o kisiyle tum yazismalar.
#  - AI gecmisi: masaustu AI uygulamasina gonderdiklerim (metin + ek adlari) ve yakalanan cevaplar, yan yana.
#  - Excel'e aktar yardimcisi.

import os, re, json, hashlib, datetime as dt, tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog


def export_excel(parent, L, title, headers, rows, author=""):
    """Listeyi Excel'e yazar ve acar."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    name = f"Inbox Radar - {title} {dt.date.today():%Y-%m-%d}.xlsx"
    path = filedialog.asksaveasfilename(parent=parent, defaultextension=".xlsx", initialfile=name,
                                        initialdir=os.path.join(os.path.expanduser("~"), "Desktop"),
                                        filetypes=[("Excel", "*.xlsx")], title=L("Excel'e aktar", "Export to Excel"))
    if not path:
        return
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = title[:31]
    ws.append(headers)
    for r in rows:
        ws.append(["" if v is None else str(v) for v in r])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(vertical="center")
    for i, h in enumerate(headers, 1):
        width = max([len(str(h))] + [len(str(r[i - 1] or "")) for r in rows[:300]])
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, width + 2), 70)
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    if author:
        wb.properties.creator = author; wb.properties.lastModifiedBy = author
    wb.properties.title = title
    try:
        wb.save(path)
    except PermissionError:
        messagebox.showinfo("Excel", L("Dosya açık olabilir, kapatıp tekrar dene.", "The file may be open; close it and retry."), parent=parent)
        return
    try:
        os.startfile(path)
    except Exception:
        pass
    return path


def make(L, ortak, app):
    """app: arama penceresi (App). Panel siniflarini dondurur."""

    def outlook():
        import win32com.client
        return win32com.client.GetActiveObject("Outlook.Application").GetNamespace("MAPI")

    def followed_stores(ns, db):
        try:
            off = set(json.loads((db.execute("select v from meta where k='stores_off'").fetchone() or ["[]"])[0] or "[]"))
        except Exception:
            off = set()
        for i in range(1, ns.Stores.Count + 1):
            try:
                st = ns.Stores.Item(i)
                if st.DisplayName not in off:
                    yield st
            except Exception:
                continue

    def mail_folders(root):
        stack = [root]
        while stack:
            f = stack.pop()
            try:
                if f.DefaultItemType == 0:
                    yield f
                for i in range(1, f.Folders.Count + 1):
                    stack.append(f.Folders.Item(i))
            except Exception:
                continue

    def key_for(store_id, entry_id):   # Dinleyici ile ayni anahtar
        return hashlib.sha1((store_id + "|" + entry_id).encode()).hexdigest()[:12]

    def parse_due(s):
        s = (s or "").strip()
        for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return dt.datetime.strptime(s, fmt).strftime("%Y-%m-%d")
            except ValueError:
                pass
        return None

    def show_date(iso):
        try:
            return dt.datetime.strptime(iso[:10], "%Y-%m-%d").strftime("%d.%m.%Y")
        except Exception:
            return iso or ""

    def name_of(sender):
        return re.sub(r"\s*<.*>$", "", sender or "").strip()

    def person_key(name):
        """Karsilastirma icin ad: 'Ad Soyad (Firma)' ve 'Ad Soyad.' da ayni kisi sayilir."""
        return ortak.norm(re.sub(r"\s*\([^)]*\)\s*$", "", name_of(name.strip()).strip("'\" ")).strip(" ."))

    def sort_key(v):
        """Siralama: bos en sona, tarih (gg.aa.yyyy) tarih gibi, sayi sayi gibi, gerisi alfabetik."""
        v = str(v).strip()
        if not v:
            return (2, "")
        m = re.match(r"^(\d{2})\.(\d{2})\.(\d{4})", v)
        if m:
            return (0, f"{m[3]}-{m[2]}-{m[1]}{v[10:]}")
        if re.match(r"^\d{4}-\d{2}-\d{2}", v):
            return (0, v)
        if re.fullmatch(r"[\d.]+", v) and re.search(r"\d", v):
            return (0, f"{float(v.replace('.', '')):020.0f}")
        return (1, v.casefold())

    def resort(t):
        """Basliga tiklanan siralamayi (varsa) yeniden uygular: liste yenilenince kaybolmasin."""
        col, desc = getattr(t, "_sort", (None, False))
        if not col:
            return
        items = sorted(t.get_children(""), key=lambda i: sort_key(t.set(i, col)), reverse=desc)
        if desc:                                     # bos olanlar ters sirada da sonda kalsin
            items = [i for i in items if str(t.set(i, col)).strip()] + [i for i in items if not str(t.set(i, col)).strip()]
        for n, i in enumerate(items):
            t.move(i, "", n)
        for c, txt in t._heads.items():
            t.heading(c, text=txt + ((" ▼" if desc else " ▲") if c == col else ""))

    def tree(parent, cols, heads, widths, sortable=True):
        t = ttk.Treeview(parent, columns=cols, show="headings", selectmode="extended")
        t._heads = dict(heads)
        def click(c):
            col, desc = getattr(t, "_sort", (None, False))
            if col == c:
                t._sort = (c, not desc)
            else:                                    # sayi/tarih: ilk tikta buyuk/yeni ustte
                vals = [t.set(i, c) for i in t.get_children("")[:50] if str(t.set(i, c)).strip()]
                t._sort = (c, bool(vals) and all(sort_key(v)[0] == 0 for v in vals))
            resort(t)
        for c in cols:
            t.heading(c, text=heads[c], command=(lambda c=c: click(c)) if sortable else "")
            t.column(c, width=widths[c], anchor="w")
        sb = ttk.Scrollbar(parent, orient="vertical", command=t.yview); t.configure(yscrollcommand=sb.set)
        t.pack(side="left", fill="both", expand=True); sb.pack(side="right", fill="y")
        return t

    # ======================================================== AKSIYONLAR
    hint = app.hint

    def panel_title(panel, text, tip):
        """Ekran basligi; aciklamasi yanindaki "?" isaretinde."""
        f = ttk.Frame(panel); f.pack(fill="x", pady=(0, 6))
        ttk.Label(f, text=text, font=("Segoe UI", 14, "bold")).pack(side="left")
        hint(f, tip).pack(side="left", padx=8)

    class ActionsPanel(ttk.Frame):
        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            panel_title(self, L("⚑ Aksiyonlar", "⚑ Actions"), L("Sağ tık → “Aksiyon listesine ekle” ile gelir. Bitince “Bitti” (ya da Delete). Outlook'ta hiçbir şey değişmez.",
                                   "Added via right-click → “Add to actions”. When finished: “Done” (or Delete). Nothing changes in Outlook."))
            bar = ttk.Frame(self); bar.pack(fill="x", pady=(0, 6))
            ttk.Button(bar, text=L("✓ Bitti", "✓ Done"), command=self.done).pack(side="left")
            ttk.Button(bar, text=L("Son tarih…", "Due date…"), command=self.set_due).pack(side="left", padx=6)
            ttk.Button(bar, text=L("📝 Not…", "📝 Note…"), command=self.set_note).pack(side="left")
            ttk.Button(bar, text=L("Maili göster", "Show mail"), command=self.show_in_list).pack(side="left", padx=6)
            ttk.Button(bar, text=L("Outlook'ta aç", "Open in Outlook"), command=self.open_mail).pack(side="left")
            ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
            ttk.Button(bar, text=L("⚑ Outlook bayraklılarını al", "⚑ Import Outlook flagged"), command=self.import_flags).pack(side="left")
            ttk.Button(bar, text=L("📊 Excel", "📊 Excel"), command=self.export).pack(side="left", padx=6)
            self.show_done = tk.BooleanVar(value=False)
            ttk.Checkbutton(bar, text=L("Bitenleri de göster", "Show done"), variable=self.show_done, command=self.load).pack(side="left", padx=6)
            self.info = ttk.Label(bar, text="", foreground="#555"); self.info.pack(side="right")
            tf = ttk.Frame(self); tf.pack(fill="both", expand=True)
            cols = ("due", "onem", "received", "sender", "subject", "note", "tags", "source")
            heads = {"due": L("Son tarih", "Due"), "onem": "★", "received": L("Mail tarihi", "Mail date"),
                     "sender": L("Kimden", "From"), "subject": L("Konu", "Subject"), "note": L("Not", "Note"),
                     "tags": L("Etiket", "Tags"), "source": L("Kaynak", "Source")}
            self.t = tree(tf, cols, heads, {"due": 90, "onem": 40, "received": 130, "sender": 170, "subject": 420,
                                            "note": 220, "tags": 110, "source": 80})
            self.t.tag_configure("late", foreground="#C00000")
            self.t.tag_configure("today", foreground="#C55A11", font=("Segoe UI", 10, "bold"))
            self.t.tag_configure("done", foreground="#999")
            self.t.bind("<Double-1>", lambda e: self.show_in_list())
            self.t.bind("<Delete>", lambda e: self.done())
            self.rows = []

        def load(self):
            today = dt.date.today().isoformat()
            self.rows = self.db.execute(
                "select a.id, a.due, coalesce(m.onem,''), m.received, m.sender, m.subject, coalesce(n.text,''), "
                "(select group_concat(tag, ', ') from tags g where g.k=a.k), a.source, a.done, a.k "
                "from actions a left join mails m on m.k = a.k left join notes n on n.k = a.k "
                + ("" if self.show_done.get() else "where a.done = 0 ") +
                "order by a.done, case when a.due = '' then 1 else 0 end, a.due, m.received desc").fetchall()
            self.t.delete(*self.t.get_children())
            for r in self.rows:
                tag = "done" if r[9] else ("late" if r[1] and r[1] < today else "today" if r[1] == today else "")
                src = "Outlook ⚑" if r[8] == "outlook" else L("elle", "manual")
                self.t.insert("", "end", iid=str(r[0]), tags=(tag,),
                              values=(show_date(r[1]), r[2], r[3] or "", (name_of(r[4]) or "—") if r[3] else L("(mail silinmiş)", "(mail gone)"),
                                      r[5] or "", (r[6] or "").replace("\n", " ")[:120], r[7] or "", src))
            resort(self.t)
            n = sum(1 for r in self.rows if not r[9])
            self.info.config(text=L(f"{n} açık aksiyon", f"{n} open actions"))
            app.refresh_nav()

        def sel(self):
            ids = [int(i) for i in self.t.selection()]
            if not ids:
                self.info.config(text=L("Önce listeden seç", "Select first"))
            return ids

        def key(self, aid):
            return self.db.execute("select k from actions where id=?", (aid,)).fetchone()[0]

        def done(self):
            ids = self.sel()
            if ids:
                self.db.executemany("update actions set done = 1 - done where id=?", [(i,) for i in ids]); self.db.commit()
                self.load(); app.mark_rows()

        def set_due(self):
            ids = self.sel()
            if not ids:
                return
            s = simpledialog.askstring(L("Son tarih", "Due date"), L("Tarih (gg.aa.yyyy) — boş bırakırsan silinir:",
                                                                     "Date (dd.mm.yyyy) — empty clears it:"), parent=self)
            if s is None:
                return
            d = parse_due(s) if s.strip() else ""
            if d is None:
                messagebox.showinfo("Ajanda", L("Tarihi 24.12.2026 gibi yaz", "Write the date like 24.12.2026"), parent=self); return
            self.db.executemany("update actions set due=? where id=?", [(d, i) for i in ids]); self.db.commit()
            self.load()

        def set_note(self):
            ids = self.sel()
            if ids:
                app.edit_note_dialog(self.key(ids[0])); self.load()

        def show_in_list(self):
            ids = self.sel()
            if ids:
                app.reveal_mail(self.key(ids[0]))

        def open_mail(self):
            ids = self.sel()
            if not ids:
                return
            r = self.db.execute("select m.entry_id, m.store_id from actions a join mails m on m.k=a.k where a.id=?", (ids[0],)).fetchone()
            try:
                outlook().GetItemFromID(r[0], r[1]).Display()
            except Exception:
                messagebox.showinfo("Ajanda", L("Mail Outlook'ta açılamadı. Outlook açık mı?", "Could not open the mail. Is Outlook running?"), parent=self)

        def export(self):
            export_excel(self, L, L("Aksiyonlar", "Actions"),
                         [L("Son tarih", "Due"), "★", L("Mail tarihi", "Mail date"), L("Kimden", "From"), L("Konu", "Subject"),
                          L("Not", "Note"), L("Etiket", "Tags"), L("Kaynak", "Source"), L("Durum", "Status")],
                         [(show_date(r[1]), r[2], r[3], name_of(r[4]), r[5], r[6], r[7], r[8],
                           L("bitti", "done") if r[9] else L("açık", "open")) for r in self.rows], app.me_name())

        def import_flags(self):
            """Outlook'ta bayrakli mailleri SADECE OKUR ve listeye ekler. Outlook'ta hicbir sey degismez."""
            try:
                ns = outlook()
            except Exception:
                messagebox.showinfo("Ajanda", L("Outlook açık değil.", "Outlook is not running."), parent=self); return
            self.config(cursor="watch"); self.info.config(text=L("Outlook bayrakları okunuyor…", "Reading Outlook flags…")); self.update()
            added = missing = 0
            now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
            try:
                for st in followed_stores(ns, self.db):
                    try:
                        sid, root = st.StoreID, st.GetRootFolder()
                    except Exception:
                        continue
                    for fo in mail_folders(root):
                        try:
                            items = fo.Items.Restrict("[FlagStatus] = 2")
                        except Exception:
                            continue
                        it = items.GetFirst()
                        while it is not None:
                            try:
                                k = key_for(sid, it.EntryID)
                                if self.db.execute("select 1 from mails where k=?", (k,)).fetchone():
                                    due = ""
                                    try:
                                        d = it.TaskDueDate
                                        if d.year < 4000:
                                            due = f"{d.year:04d}-{d.month:02d}-{d.day:02d}"
                                    except Exception:
                                        pass
                                    added += self.db.execute("insert or ignore into actions (k, added, due, source) values (?,?,?, 'outlook')",
                                                             (k, now, due)).rowcount
                                else:
                                    missing += 1
                            except Exception:
                                pass
                            it = items.GetNext()
                        self.update()
                self.db.commit()
            finally:
                self.config(cursor="")
            self.load(); app.mark_rows()
            msg = L(f"Outlook'tan {added} yeni aksiyon eklendi", f"{added} new actions from Outlook")
            if missing:
                msg += L(f" · {missing} bayraklı mail veritabanında yok (önce “Şimdi güncelle”)",
                         f" · {missing} flagged mails not in database (run “Update now” first)")
            self.info.config(text=msg)

    # ======================================================== KISILER
    class PeoplePanel(ttk.Frame):
        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            panel_title(self, L("👤 Kişiler", "👤 People"), L("Bana mail atan kişiler (sistem/kurum adresleri hariç). Tıkla → kişi kartı altta açılır. Çift tık → o kişiden gelen mailler.",
                                   "People who mail me (system addresses excluded). Click → person card below. Double-click → mails from that person."))
            bar = ttk.Frame(self); bar.pack(fill="x", pady=(0, 6))
            ttk.Label(bar, text=L("Ara:", "Search:")).pack(side="left")
            self.q = tk.StringVar(); self.q.trace_add("write", lambda *a: self.fill())
            ttk.Entry(bar, textvariable=self.q, width=30).pack(side="left", padx=6)
            ttk.Label(bar, text=L("Dönem:", "Period:")).pack(side="left", padx=(12, 0))
            self.per = {L("Son 30 gün", "Last 30 days"): 30, L("Son 90 gün", "Last 90 days"): 90,
                        L("Son 1 yıl", "Last year"): 365, L("Tümü", "All"): 36500}
            self.per_v = tk.StringVar(value=L("Son 30 gün", "Last 30 days"))
            cb = ttk.Combobox(bar, textvariable=self.per_v, values=list(self.per), state="readonly", width=12)
            cb.pack(side="left", padx=6); cb.bind("<<ComboboxSelected>>", lambda e: self.load())
            ttk.Button(bar, text=L("📊 Excel", "📊 Excel"), command=self.export).pack(side="left", padx=6)
            self.info = ttk.Label(bar, text="", foreground="#555"); self.info.pack(side="right")
            pw = ttk.PanedWindow(self, orient="vertical"); pw.pack(fill="both", expand=True)
            tf = ttk.Frame(pw); pw.add(tf, weight=1); cf = ttk.Frame(pw); pw.add(cf, weight=1)
            c = self.card = tk.Text(cf, wrap="none", height=14, font=("Segoe UI", 10), padx=14, pady=8, cursor="arrow", spacing1=1, spacing3=1, tabs=("110",), state="disabled")
            cs = ttk.Scrollbar(cf, orient="vertical", command=c.yview); c.configure(yscrollcommand=cs.set)
            c.pack(side="left", fill="both", expand=True, pady=(6, 0)); cs.pack(side="right", fill="y")
            c.tag_configure("name", font=("Segoe UI", 13, "bold")); c.tag_configure("h", font=("Segoe UI", 10, "bold"), foreground="#12365E", spacing1=8)
            c.tag_configure("dim", foreground="#888")
            c.tag_bind("ln", "<Enter>", lambda e: c.config(cursor="hand2")); c.tag_bind("ln", "<Leave>", lambda e: c.config(cursor="arrow"))
            cols = ("name", "addr", "n", "star", "last", "mine", "acts")
            heads = {"name": L("Kişi", "Person"), "addr": L("Adres", "Address"), "n": L("Gelen", "Received"),
                     "star": L("★ bana özel", "★ personal"), "last": L("Son mail", "Last mail"),
                     "mine": L("Benim son mailim", "My last mail"), "acts": L("Açık aksiyon", "Open actions")}
            self.t = tree(tf, cols, heads, {"name": 220, "addr": 260, "n": 70, "star": 90, "last": 130, "mine": 130, "acts": 90})
            self.t.configure(selectmode="browse")
            self.t.bind("<Double-1>", lambda e: self.open_person() if self.t.identify_region(e.x, e.y) == "cell" else None)
            self.t.bind("<Return>", lambda e: self.open_person())
            self.t.bind("<<TreeviewSelect>>", lambda e: self.t.selection() and self.show_card(self.all[int(self.t.selection()[0])][7]))
            self.all = []; self.loaded = False; self.carded = ""

        def open_card(self, sender):
            """Mail listesinden gelindi: kisi listede varsa sec, yoksa (eski ya da ortak kutu) sadece karti goster."""
            self.q.set("")
            if not self.loaded:
                self.load()
            i = next((str(i) for i, o in enumerate(self.all) if o[7] == sender), None)
            if i and self.t.exists(i):
                self.t.selection_set(i); self.t.see(i)
            else:
                self.t.selection_set(())
            self.show_card(sender)

        def show_card(self, sender):
            """Kisi karti: kim kimden ne bekliyor, acik aksiyonlar, son konular."""
            db, c, me = self.db, self.card, person_key(sender); self.carded = sender
            c.config(state="normal"); c.delete("1.0", "end")
            for g in c.tag_names():
                if g.startswith("k_"):
                    c.tag_delete(g)
            def rows(title, rs, none=""):
                c.insert("end", title + "\n", ("h",))
                for k, when, text in rs:
                    i = f"k_{c.index('end-1c')}"; c.insert("end", f"{when}\t{text[:140]}\n", ("ln", i)); c.tag_bind(i, "<Button-1>", lambda e, k=k: app.reveal_mail(k))
                if not rs:
                    c.insert("end", (none or L("yok", "none")) + "\n", ("dim",))
            d8 = lambda s: f"{s[8:10]}.{s[5:7]}.{s[:4]}"
            to_him = lambda to: any(person_key(p) == me for p in (to or "").split(";") if p.strip())
            got = db.execute("select k, received, subject, kok from mails indexed by ix_mails_sender where sender = ? order by received desc limit 200", (sender,)).fetchall()
            mine = [r for r in db.execute("select received, to_, id from mails where ben = 1 order by received desc").fetchall() if to_him(r[1])][:200]
            ids = [r[2] for r in mine]
            sent = db.execute(f"select k, received, subject, kok from mails where id in ({','.join('?' * len(ids))})", ids).fetchall() if ids else []
            c.insert("end", name_of(sender) + "\n", ("name",))
            c.insert("end", f"{ortak.smtp_of(sender) or '-'}  ·  " + L("ondan son mail: ", "last from them: ") + (d8(got[0][1]) if got else "-")
                     + L("  ·  senden son mail: ", "  ·  last from you: ") + (d8(mine[0][0]) if mine else "-") + "\n", ("dim",))
            w, a = app.view_where("bekleyen")
            rs = db.execute("select m.k, m.received, m.subject from mails m where m.sender = ? and " + " and ".join(f"({x})" for x in w) + " order by m.received", [sender] + a).fetchall()
            rows(L(f"↩ Senden bekliyor ({len(rs)})", f"↩ Waiting for you ({len(rs)})"), [(r[0], d8(r[1]), r[2] or "-") for r in rs])
            w, a = app.view_where("gelmeyen")
            rs = [r for r in db.execute("select m.k, m.received, m.subject, m.to_ from mails m where " + " and ".join(f"({x})" for x in w) + " order by m.received", a).fetchall() if to_him(r[3])]
            rows(L(f"⏳ Sen ondan bekliyorsun ({len(rs)})", f"⏳ You are waiting for them ({len(rs)})"), [(r[0], d8(r[1]), r[2] or "-") for r in rs])
            rs = db.execute("select a.k, a.due, coalesce(nullif(a.note, ''), m.subject, '-') from actions a cross join mails m on m.k = a.k where a.done = 0 and m.sender = ? order by a.due", (sender,)).fetchall()
            if rs:
                rows(L(f"⚑ Açık aksiyonlar ({len(rs)})", f"⚑ Open actions ({len(rs)})"), [(r[0], show_date(r[1]) or "-", r[2]) for r in rs])
            tp = {}
            for r in sorted(got + sent, key=lambda r: r[1] or "", reverse=True):
                tp.setdefault(r[3] if r[3] is not None else ortak.konu_kok(r[2]), []).append(r)
            rows(L("Son konular", "Recent subjects"), [(v[0][0], d8(v[0][1]), (ortak.SUBJ_PREFIX.sub("", v[0][2] or "") or "-") + (f"   ({len(v)} mail)" if len(v) > 1 else "")) for v in list(tp.values())[:8]])
            c.config(state="disabled"); c.yview_moveto(0)

        def load(self):
            self.loaded = True
            days = self.per.get(self.per_v.get(), 30)
            since = (dt.datetime.now() - dt.timedelta(days=days)).strftime("%Y-%m-%d")
            self.config(cursor="watch"); self.update()
            try:
                rows = self.db.execute(
                    "select sender, count(*), sum(onem like '%★%'), max(received) from mails indexed by ix_mails_liste "
                    "where ben=0 and received>=? group by sender order by max(received) desc limit 800", (since,)).fetchall()
                acts = dict(self.db.execute("select m.sender, count(*) from actions a cross join mails m on m.k=a.k where a.done=0 group by m.sender").fetchall())
                out = []
                for snd, n, star, last in rows:
                    nm = name_of(snd)
                    if not nm or ortak.AUTO_SENDER.search(snd or "") or ortak.org_name(nm):
                        continue
                    out.append([nm, ortak.smtp_of(snd), n, star or 0, last, "", acts.get(snd, 0), snd])
                # benim o kisiye son mailim (isimle, Kime alaninda)
                mine = {}                                # tek geciste: kisi basina ayri sorgu cok yavasti
                for rec, to in self.db.execute("select received, to_ from mails where ben=1"):
                    for p in (to or "").split(";"):
                        p = person_key(p)
                        if p and (rec or "") > mine.get(p, ""):
                            mine[p] = rec
                for o in out:
                    o[5] = mine.get(person_key(o[0]), "")
                self.all = out
            finally:
                self.config(cursor="")
            self.fill()

        def fill(self):
            q = ortak.norm(self.q.get().strip())
            self.t.delete(*self.t.get_children())
            n = 0
            for i, o in enumerate(self.all):
                if q and q not in ortak.norm(o[0] + " " + o[1]):
                    continue
                self.t.insert("", "end", iid=str(i), values=o[:7]); n += 1
            resort(self.t)
            self.info.config(text=L(f"{n} kişi", f"{n} people"))

        def open_person(self):
            sel = self.t.selection()
            if sel:
                app.show_person(self.all[int(sel[0])][7])

        def export(self):
            export_excel(self, L, L("Kişiler", "People"),
                         [L("Kişi", "Person"), L("Adres", "Address"), L("Gelen", "Received"), L("★ bana özel", "★ personal"),
                          L("Son mail", "Last mail"), L("Benim son mailim", "My last mail"), L("Açık aksiyon", "Open actions")],
                         [o[:7] for o in self.all], app.me_name())

    def show_markdown(t, text):
        """AI cevabindaki markdown bicimleri, ek kutuphane olmadan: basliklar, **kalin**, *italik*, ~~ustu cizili~~,
        `kod`, ``` kod blogu ```, tablolar, maddeler (ic ice), numarali liste, > alinti, --- ayirici, [link](adres)."""
        import webbrowser
        F = "Segoe UI"
        t.tag_configure("b", font=(F, 10, "bold")); t.tag_configure("i", font=(F, 10, "italic"))
        t.tag_configure("bi", font=(F, 10, "bold italic")); t.tag_configure("s", overstrike=True)
        t.tag_configure("h1", font=(F, 14, "bold"), spacing1=8, spacing3=4)
        t.tag_configure("h2", font=(F, 12, "bold"), spacing1=6, spacing3=3)
        t.tag_configure("h3", font=(F, 11, "bold"), spacing1=4, spacing3=2)
        t.tag_configure("code", font=("Consolas", 10), background="#F2F2F2")
        t.tag_configure("pre", font=("Consolas", 10), background="#F2F2F2", lmargin1=12, lmargin2=12)
        t.tag_configure("tbl", font=("Consolas", 10))
        t.tag_configure("tblh", font=("Consolas", 10, "bold"))
        t.tag_configure("quote", foreground="#555", font=(F, 10, "italic"), lmargin1=16, lmargin2=16)
        t.tag_configure("link", foreground="#0563C1", underline=True)
        t.tag_bind("link", "<Enter>", lambda e: t.config(cursor="hand2"))
        t.tag_bind("link", "<Leave>", lambda e: t.config(cursor=""))
        links = {}
        def inline(line, base=()):
            rx = r"(\*\*\*[^*\n]+?\*\*\*|\*\*[^*\n]+?\*\*|__[^_\n]+?__|~~[^~\n]+?~~|`[^`\n]+`|\[[^\]\n]+\]\([^)\s]+\)|(?<![\w*])\*[^*\s][^*\n]*?\*(?!\w)|(?<!\w)_[^_\s][^_\n]*?_(?!\w))"
            for part in re.split(rx, line):
                if not part:
                    continue
                if part.startswith("***") and part.endswith("***") and len(part) > 6:
                    t.insert("end", part[3:-3], base + ("bi",))
                elif part[:2] in ("**", "__") and part.endswith(part[:2]) and len(part) > 4:
                    inline(part[2:-2], base + ("b",))
                elif part.startswith("~~") and part.endswith("~~") and len(part) > 4:
                    t.insert("end", part[2:-2], base + ("s",))
                elif part[0] == "`" and part[-1] == "`" and len(part) > 2:
                    t.insert("end", part[1:-1], base + ("code",))
                elif part[0] == "[" and part.endswith(")") and "](" in part:
                    label, url = part[1:-1].split("](", 1)
                    tag = f"link{len(links)}"; links[tag] = url
                    t.tag_bind(tag, "<Button-1>", lambda e, u=url: webbrowser.open(u))
                    t.insert("end", label, base + ("link", tag))
                elif part[0] in "*_" and part[-1] == part[0] and len(part) > 2:
                    t.insert("end", part[1:-1], base + (("bi",) if "b" in base else ("i",)))
                else:
                    t.insert("end", part, base)
        def cells(row):
            row = row.strip()
            if row.startswith("|"): row = row[1:]
            if row.endswith("|"): row = row[:-1]
            return [c.strip() for c in row.split("|")]
        def plain(c):
            return re.sub(r"\*\*|__|`|~~|\[([^\]]*)\]\([^)]*\)", lambda m: m.group(1) or "", c)
        lines, i = text.replace("\r\n", "\n").split("\n"), 0
        while i < len(lines):
            line = lines[i]
            if line.strip().startswith("```"):                          # kod blogu
                i += 1; block = []
                while i < len(lines) and not lines[i].strip().startswith("```"):
                    block.append(lines[i]); i += 1
                t.insert("end", "\n".join(block) + "\n", "pre"); i += 1; continue
            if line.strip().startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|?\s*:?-{2,}", lines[i + 1]):
                rows = [cells(line)]; i += 2                             # tablo
                while i < len(lines) and lines[i].strip().startswith("|"):
                    rows.append(cells(lines[i])); i += 1
                n = max(len(r) for r in rows)
                rows = [[plain(c) for c in r] + [""] * (n - len(r)) for r in rows]
                w = [min(40, max(len(r[k]) for r in rows)) for k in range(n)]
                for k, r in enumerate(rows):
                    t.insert("end", "  ".join(c[:40].ljust(w[j]) for j, c in enumerate(r)).rstrip() + "\n", "tblh" if k == 0 else "tbl")
                    if k == 0:
                        t.insert("end", "  ".join("─" * x for x in w) + "\n", "tbl")
                continue
            mh = re.match(r"^\s{0,3}(#{1,6})\s+(.*?)\s*#*$", line)
            if mh:
                t.insert("end", plain(mh.group(2)) + "\n", "h" + str(min(3, len(mh.group(1))))); i += 1; continue
            if re.match(r"^\s*([-*_])(\s*\1){2,}\s*$", line):           # --- ayirici
                t.insert("end", "─" * 40 + "\n"); i += 1; continue
            mq = re.match(r"^\s*>\s?(.*)$", line)
            if mq:
                inline(mq.group(1), ("quote",)); t.insert("end", "\n"); i += 1; continue
            mb = re.match(r"^(\s*)[-*+]\s+(\[[ xX]\]\s+)?(.*)$", line)  # madde (ic ice), [ ] / [x]
            if mb:
                box = ("☑ " if "x" in mb.group(2).lower() else "☐ ") if mb.group(2) else ""
                t.insert("end", "    " * (len(mb.group(1).expandtabs(4)) // 2) + "• " + box)
                inline(mb.group(3)); t.insert("end", "\n"); i += 1; continue
            mn = re.match(r"^(\s*)(\d+[.)])\s+(.*)$", line)               # numarali
            if mn:
                t.insert("end", "    " * (len(mn.group(1).expandtabs(4)) // 2) + mn.group(2) + " ")
                inline(mn.group(3)); t.insert("end", "\n"); i += 1; continue
            inline(line); t.insert("end", "\n"); i += 1

    # ======================================================== AI GECMISI
    class AIPanel(ttk.Frame):
        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            panel_title(self, L("🤖 AI geçmişi", "🤖 AI history"), L("AI'a gönderdiklerin ve cevapları. Cevap: AI uygulamasında cevabın “Kopyala” düğmesine bas, Inbox Radar yakalar "
                                   "(ya da sonradan “📥 Panodakini cevap yap”). Sen silene kadar durur.",
                                   "What you sent to AI and the answers. Answer: press “Copy” under the answer in the AI app, Inbox Radar catches it "
                                   "(or later “📥 Use clipboard as answer”). Kept until you delete it."))
            bar = ttk.Frame(self); bar.pack(fill="x", pady=(0, 6))
            ttk.Button(bar, text=L("📋 Cevabı kopyala", "📋 Copy answer"), command=self.copy_answer).pack(side="left")
            ttk.Button(bar, text=L("📥 Panodakini cevap yap", "📥 Use clipboard as answer"), command=self.paste_answer).pack(side="left", padx=6)
            ttk.Button(bar, text=L("Maili göster", "Show mail"), command=self.show_mail).pack(side="left")
            ttk.Button(bar, text=L("🗑 Sil", "🗑 Delete"), command=self.delete).pack(side="left", padx=6)
            self.info = ttk.Label(bar, text="", foreground="#555"); self.info.pack(side="right")
            pw = ttk.PanedWindow(self, orient="vertical"); pw.pack(fill="both", expand=True)
            tf = ttk.Frame(pw); pw.add(tf, weight=1)
            cols = ("at", "app", "subject", "request", "files", "status")
            heads = {"at": L("Tarih", "Date"), "app": L("Uygulama", "App"), "subject": L("Mail konusu", "Mail subject"),
                     "request": L("İstek", "Request"), "files": L("Ekler", "Attachments"), "status": L("Durum", "Status")}
            self.t = tree(tf, cols, heads, {"at": 130, "app": 120, "subject": 420, "request": 150, "files": 220, "status": 130})
            self.t.configure(selectmode="browse")
            self.t.bind("<<TreeviewSelect>>", lambda e: self.show())
            self.t.bind("<Delete>", lambda e: self.delete())
            bf = ttk.PanedWindow(pw, orient="horizontal"); pw.add(bf, weight=2)
            self.sent, self.ans = [], []
            for title, attr in ((L("Gönderilen", "Sent"), "sent_txt"), (L("AI cevabı", "AI answer"), "ans_txt")):
                f = ttk.Frame(bf, padding=(0, 4, 6, 0)); bf.add(f, weight=1)
                ttk.Label(f, text=title, font=("Segoe UI", 10, "bold")).pack(anchor="w")
                t = tk.Text(f, wrap="word", font=("Segoe UI", 10), padx=8, pady=6)
                sb = ttk.Scrollbar(f, orient="vertical", command=t.yview); t.configure(yscrollcommand=sb.set)
                t.pack(side="left", fill="both", expand=True); sb.pack(side="right", fill="y")
                setattr(self, attr, t)
            self.loaded = False

        def status_text(self, r):
            if r["answer"]:
                return L("✓ cevap var", "✓ answered")
            st = r["status"] or ""
            return {"gönderildi": L("… cevap bekleniyor", "… waiting for answer"),
                    "gönderiliyor": L("gönderiliyor", "sending")}.get(st, "⚠ " + st)

        def load(self, select_k=None, select_id=None):
            self.loaded = True
            cur = self.t.selection()
            rows = self.db.execute("select id, at, app, subject, request, files, status, answer, k, ids from ai_log order by at desc, id desc").fetchall()
            self.rows = {str(r[0]): dict(zip(("id", "at", "app", "subject", "request", "files", "status", "answer", "k", "ids"), r)) for r in rows}
            self.t.delete(*self.t.get_children())
            for r in rows:
                d = self.rows[str(r[0])]
                self.t.insert("", "end", iid=str(r[0]), values=(r[1], r[2], r[3] or "", r[4] or "", r[5] or "", self.status_text(d)))
            resort(self.t)
            pick = None
            if select_id and self.t.exists(str(select_id)):
                pick = str(select_id)
            elif select_k:
                mid = self.db.execute("select id from mails where k=?", (select_k,)).fetchone()
                for r in rows:
                    if r[8] == select_k or (mid and str(mid[0]) in (r[9] or "").split(",")):
                        pick = str(r[0]); break
            elif cur and self.t.exists(cur[0]):
                pick = cur[0]
            elif rows:
                pick = str(rows[0][0])
            if pick:
                self.t.selection_set(pick); self.t.focus(pick); self.t.see(pick)
            else:
                self.show()
            n = len(rows); w = sum(1 for r in rows if not r[7])
            self.info.config(text=L(f"{n} gönderim · {w} cevapsız", f"{n} sent · {w} without answer"))

        def current(self):
            sel = self.t.selection()
            return self.rows.get(sel[0]) if sel else None

        def show(self):
            r = self.current()
            full = self.db.execute("select sent, answer from ai_log where id=?", (r["id"],)).fetchone() if r else ("", "")
            for t, v in ((self.sent_txt, full[0]), (self.ans_txt, full[1] or (L("(henüz cevap yok: AI uygulamasında cevabın altındaki “Kopyala”ya bas)",
                                                                                   "(no answer yet: press “Copy” under the answer in the AI app)") if r else ""))):
                t.config(state="normal"); t.delete("1.0", "end")
                if t is self.ans_txt:
                    show_markdown(t, v or "")
                else:
                    t.insert("1.0", v or "")
                t.config(state="disabled")

        def copy_answer(self):
            r = self.current()
            if r and r["answer"]:
                app.root.clipboard_clear(); app.root.clipboard_append(r["answer"])
                self.info.config(text=L("Cevap panoya kopyalandı", "Answer copied"))

        def paste_answer(self):
            r = self.current()
            if not r:
                self.info.config(text=L("Önce listeden seç", "Select first")); return
            try:
                text = app.root.clipboard_get()
            except tk.TclError:
                text = ""
            if not text.strip():
                self.info.config(text=L("Panoda metin yok", "No text on the clipboard")); return
            app.ai_save_answer(r["id"], text)

        def show_mail(self):
            r = self.current()
            if r:
                k = r["k"] or ""
                app.reveal_mail(k)

        def delete(self):
            r = self.current()
            if r and messagebox.askyesno("Inbox Radar", L("Bu kayıt (gönderilen metin ve cevap) silinsin mi? Geri alınamaz.",
                                                          "Delete this record (sent text and answer)? This cannot be undone."), parent=self):
                self.db.execute("delete from ai_log where id=?", (r["id"],)); self.db.commit()
                self.load(); app.refresh_nav()

    # ======================================================== GRUPLAR
    class GroupsPanel(ttk.Frame):
        """Mailleri kisi / adres / firma / konu / ay / klasore gore ic ice gruplar. Sadece gosterir."""
        MAX_ROWS = 1000                      # bir grubun icinde gosterilen en fazla mail

        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            panel_title(self, L("🗂 Gruplar", "🗂 Groups"), L("Grubu açmak için ▸ işaretine bas. Maile çift tık → o maile gider.",
                                   "Press ▸ to open a group. Double-click a mail → go to that mail."))
            bar = ttk.Frame(self); bar.pack(fill="x", pady=(0, 6))
            self.keys = {L("Kişi", "Person"): "person", L("Mail adresi", "Mail address"): "addr", L("Firma (alan adı)", "Company (domain)"): "domain",
                         L("Konu", "Subject"): "topic", L("Ay", "Month"): "month", L("Klasör", "Folder"): "folder"}
            none = L("(yok)", "(none)"); self.keys2 = {**self.keys, none: None}
            self.per = {L("Son 30 gün", "Last 30 days"): 30, L("Son 90 gün", "Last 90 days"): 90,
                        L("Son 1 yıl", "Last year"): 365, L("Tümü", "All"): 36500}
            self.g1 = tk.StringVar(value=L("Kişi", "Person")); self.g2 = tk.StringVar(value=L("Ay", "Month"))
            self.per_v = tk.StringVar(value=L("Son 90 gün", "Last 90 days"))
            for text, var, vals, w, fn in ((L("Grupla:", "Group by:"), self.g1, self.keys2, 17, self.fill), (L("sonra:", "then:"), self.g2, self.keys2, 17, self.fill),
                                           (L("Dönem:", "Period:"), self.per_v, self.per, 12, self.load)):
                ttk.Label(bar, text=text).pack(side="left")
                cb = ttk.Combobox(bar, textvariable=var, values=list(vals), state="readonly", width=w); cb.pack(side="left", padx=(4, 10))
                cb.bind("<<ComboboxSelected>>", lambda e, fn=fn: fn())
            ttk.Label(bar, text=L("Ara:", "Search:")).pack(side="left")
            self.q = tk.StringVar(); self.q_after = None; self.q.trace_add("write", lambda *a: self.typed())
            ttk.Entry(bar, textvariable=self.q, width=22).pack(side="left", padx=(4, 10))
            self.mine = tk.BooleanVar(value=False); self.only_un = tk.BooleanVar(value=False)
            ttk.Checkbutton(bar, text=L("gönderdiklerim de", "my sent mails too"), variable=self.mine, command=self.load).pack(side="left")
            ttk.Checkbutton(bar, text=L("sadece okunmamış", "unread only"), variable=self.only_un, command=self.load).pack(side="left", padx=8)
            ttk.Button(bar, text="↻", width=3, command=self.load).pack(side="left")
            self.tbar = ttk.Frame(self); self.bar = bar
            self.tl = ttk.Label(self.tbar, foreground="#1F4E78", font=("Segoe UI", 10, "bold")); self.tl.pack(side="left")
            ttk.Button(self.tbar, text=L("✕ Konu filtresini kaldır", "✕ Remove subject filter"), command=lambda: self.set_topic(None)).pack(side="left", padx=10)
            self.info = ttk.Label(self, foreground="#555"); self.info.pack(side="bottom", anchor="w", pady=(4, 0))
            tf = ttk.Frame(self); tf.pack(fill="both", expand=True)
            self.t = ttk.Treeview(tf, columns=("who", "n", "un", "last"), selectmode="browse")
            self.heads = {"#0": L("Grup / mail", "Group / mail"), "who": L("Kimden", "From"), "n": L("Mail", "Mails"),
                          "un": L("Okunmamış", "Unread"), "last": L("Son mail", "Last mail")}
            for c, w in (("#0", 560), ("who", 200), ("n", 70), ("un", 90), ("last", 140)):
                self.t.heading(c, text=self.heads[c], command=(lambda c=c: self.sort_by(c)) if c != "who" else "")
                self.t.column(c, width=w, anchor="w", stretch=(c == "#0"))
            sb = ttk.Scrollbar(tf, orient="vertical", command=self.t.yview); self.t.configure(yscrollcommand=sb.set)
            self.t.pack(side="left", fill="both", expand=True); sb.pack(side="right", fill="y")
            self.t.tag_configure("grp", font=("Segoe UI", 10)); self.t.tag_configure("un", font=("Segoe UI", 10, "bold"))
            self.t.bind("<<TreeviewOpen>>", lambda e: self.expand(self.t.focus()))
            self.t.bind("<Double-1>", self.dbl); self.t.bind("<Return>", lambda e: self.go())
            self.sort = ("last", True); self.topic = None; self.rows = []; self.nodes = {}; self.loaded = False

        def typed(self):
            if self.q_after:
                self.after_cancel(self.q_after)
            self.q_after = self.after(250, self.fill)

        def set_topic(self, kok):
            """kok: bu konudaki butun mailler, tarih sirasiyla ve gruplamadan (None: filtreyi kaldir)."""
            if kok is not None and self.topic is None:
                self.before = (self.g1.get(), self.g2.get())
                none = list(self.keys2)[-1]; self.g1.set(none); self.g2.set(none)
            elif kok is None and self.topic is not None:
                self.g1.set(self.before[0]); self.g2.set(self.before[1])
            self.topic = kok
            if kok is None:
                self.tbar.pack_forget()
            else:
                self.q.set("")
                self.tl.config(text=L("▸ Konu: ", "▸ Subject: ") + (kok[:90] or "-")); self.tbar.pack(fill="x", pady=(0, 6), after=self.bar)
            self.load()

        def load(self):
            self.loaded = True
            w, a = [], []
            if self.topic is not None:       # konu: donem ve gonderen secimi karismasin, hepsi gelsin
                w.append("(m.kok = ? or (m.kok is null and konu_kok(m.subject) = ?))"); a += [self.topic, self.topic]
            else:
                w.append("m.received >= ?")
                a.append((dt.datetime.now() - dt.timedelta(days=self.per[self.per_v.get()])).strftime("%Y-%m-%d"))
                if not self.mine.get():
                    w.append("coalesce(m.ben, 0) = 0")
            if self.only_un.get():
                w.append("m.unread = 1")
            hid = sorted(getattr(app, "hidden_stores", None) or ())
            if hid:
                w.append(f"m.store not in ({','.join('?' * len(hid))})"); a += hid
            self.config(cursor="watch"); self.update_idletasks()
            try:
                self.rows = self.db.execute("select m.k, m.received, m.sender, m.subject, m.folder, coalesce(m.unread, 0), m.kok from mails m where "
                                            + " and ".join(w) + " order by m.received desc", a).fetchall()
            finally:
                self.config(cursor="")
            self.fill()

        def key_of(self, r, by):
            """(anahtar, gorunen ad)"""
            if by == "month":
                return (r[1] or "")[:7], (r[1] or "")[:7]
            if by == "topic":
                s = r[6] if r[6] is not None else ortak.konu_kok(r[3]); return s, s or L("(konu yok)", "(no subject)")
            if by == "folder":
                return r[4], (r[4] or "").lstrip("\\") or "-"
            addr = ortak.smtp_of(r[2]).lower()
            if by == "domain":
                d = addr.split("@")[-1]; return d, d or L("(adres yok)", "(no address)")
            if by == "addr":
                return addr or person_key(r[2] or ""), addr or name_of(r[2]) or "-"
            return person_key(r[2] or "") or addr, name_of(r[2]) or addr or "-"

        def month_name(self, ym):
            tr = "Ocak Şubat Mart Nisan Mayıs Haziran Temmuz Ağustos Eylül Ekim Kasım Aralık".split()
            en = "January February March April May June July August September October November December".split()
            try:
                i = int(ym[5:7]) - 1; return f"{L(tr[i], en[i])} {ym[:4]}"
            except (ValueError, IndexError):
                return ym or "-"

        def fill(self):
            self.q_after = None
            q = ortak.norm(self.q.get().strip()).split()
            rows = [r for r in self.rows if all(x in ortak.norm((r[2] or "") + " " + (r[3] or "")) for x in q)] if q else self.rows
            by = [b for b in (self.keys2[self.g1.get()], self.keys2[self.g2.get()]) if b]
            if len(by) == 2 and by[0] == by[1]:
                by = by[:1]
            self.t.delete(*self.t.get_children()); self.nodes = {}
            self.add_rows("", rows, by)
            un = sum(r[5] for r in rows); top = len(self.t.get_children()) if by else 0
            self.info.config(text=(f"{top} " + L("grup", "groups") + "  ·  " if by else "") + f"{len(rows)} mail  ·  {un} " + L("okunmamış", "unread"))
            for c, txt in self.heads.items():
                self.t.heading(c, text=txt + ((" ▼" if self.sort[1] else " ▲") if c == self.sort[0] else ""))

        def add_rows(self, parent, rows, by):
            if not by:
                rows = sorted(rows, key=lambda r: r[1] or "", reverse=self.sort[1] if self.sort[0] == "last" else True)
                for r in rows[:self.MAX_ROWS]:
                    self.t.insert(parent, "end", iid="m:" + r[0], text="✉ " + (r[3] or "-"), values=(name_of(r[2]), "", "●" if r[5] else "", r[1]),
                                  tags=("un",) if r[5] else ())
                if len(rows) > self.MAX_ROWS:
                    self.t.insert(parent, "end", text=L(f"… {len(rows) - self.MAX_ROWS} mail daha (dönemi daralt)", f"… {len(rows) - self.MAX_ROWS} more (narrow the period)"))
                return
            groups = {}
            for r in rows:
                k, name = self.key_of(r, by[0])
                groups.setdefault(k, [name, []])[1].append(r)
            data = [(name, k, len(rs), sum(r[5] for r in rs), max(r[1] or "" for r in rs), rs) for k, (name, rs) in groups.items()]
            data.sort(key=lambda d: d[4], reverse=True)                   # esitlikte yeni ustte
            col = {"#0": lambda d: d[1] if by[0] == "month" else ortak.norm(d[0]), "n": lambda d: d[2], "un": lambda d: d[3], "last": lambda d: d[4]}[self.sort[0]]
            data.sort(key=col, reverse=self.sort[1])
            for name, k, n, un, last, rs in data:
                iid = f"g{len(self.nodes)}"; self.nodes[iid] = (rs, by[1:])
                self.t.insert(parent, "end", iid=iid, text=self.month_name(name) if by[0] == "month" else name, values=("", n, un or "", last), tags=("grp",))
                self.t.insert(iid, "end", iid=iid + ":x")                 # acilinca doldurulur

        def expand(self, iid):
            if self.t.exists(iid + ":x"):
                self.t.delete(iid + ":x"); self.add_rows(iid, *self.nodes[iid])

        def sort_by(self, c):
            self.sort = (c, not self.sort[1] if self.sort[0] == c else c != "#0"); self.fill()

        def dbl(self, e):
            if self.t.identify_row(e.y).startswith("m:"):
                self.go(); return "break"

        def go(self):
            sel = self.t.selection()
            if sel and sel[0].startswith("m:"):
                app.reveal_mail(sel[0][2:])

    # ======================================================== NUMARALI YAZISMALAR + BELGE GECMISI
    class DocsPanel(ttk.Frame):
        """Transmittal/letter listesi: ayni mailin kopyalari tek satir. Numara verilirse o belgenin butun gecmisi."""
        MIN_SERIES = 5                       # bir numara dizisi sayilmak icin en az bu kadar farkli numara
        MAX_HIST = 400

        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            panel_title(self, L("Transmittal ve belgeler", "Transmittals and documents"), L(
                "Aynı mail birkaç kutudan geldiyse tek satırdır, ▸ ile kopyaları açılır.\nCevap ve yorumlar ayrı satırda kalır. Hiçbir mail silinmez.\nÇift tık: maile git. Sağ tık: belge geçmişi.",
                "The same mail received through several mailboxes is one row, ▸ opens the copies.\nReplies and comments stay on their own row. Nothing is deleted.\nDouble-click: go to the mail. Right-click: document history."))
            bar = ttk.Frame(self); bar.pack(fill="x", pady=(0, 6)); self.bar = bar
            ttk.Label(bar, text=L("Ara:", "Search:")).pack(side="left")
            self.q = tk.StringVar(); self.q_after = None; self.q.trace_add("write", lambda *a: self.typed())
            ttk.Entry(bar, textvariable=self.q, width=28).pack(side="left", padx=(4, 10))
            self.all_kinds = L("(tüm türler)", "(all types)")
            self.kind = tk.StringVar(value=self.all_kinds)
            ttk.Label(bar, text=L("Tür:", "Type:")).pack(side="left")
            self.kcb = ttk.Combobox(bar, textvariable=self.kind, state="readonly", width=26); self.kcb.pack(side="left", padx=(4, 10))
            self.kcb.bind("<<ComboboxSelected>>", lambda e: self.fill())
            self.per = {L("Son 7 gün", "Last 7 days"): 7, L("Son 30 gün", "Last 30 days"): 30, L("Son 90 gün", "Last 90 days"): 90, L("Son 1 yıl", "Last year"): 365}
            self.per_v = tk.StringVar(value=L("Son 30 gün", "Last 30 days"))
            ttk.Label(bar, text=L("Dönem:", "Period:")).pack(side="left")
            pc = ttk.Combobox(bar, textvariable=self.per_v, values=list(self.per), state="readonly", width=12); pc.pack(side="left", padx=(4, 10))
            pc.bind("<<ComboboxSelected>>", lambda e: self.load())
            ttk.Button(bar, text="↻", width=3, command=self.load).pack(side="left")
            ttk.Button(bar, text=L("Excel'e aktar", "Export to Excel"), command=self.export).pack(side="left", padx=8)
            self.hbar = ttk.Frame(self)
            ttk.Button(self.hbar, text=L("← Listeye dön", "← Back to list"), command=lambda: self.set_number(None)).pack(side="left")
            self.hl = ttk.Label(self.hbar, foreground="#1F4E78", font=("Segoe UI", 11, "bold")); self.hl.pack(side="left", padx=10)
            self.info = ttk.Label(self, foreground="#555"); self.info.pack(side="bottom", anchor="w", pady=(4, 0))
            tf = ttk.Frame(self); tf.pack(fill="both", expand=True)
            self.heads = {"#0": L("Numara", "Number"), "date": L("Tarih", "Date"), "who": L("Kimden", "From"), "subj": L("Konu", "Subject"),
                          "text": L("Ne diyor", "What it says"), "n": L("Kopya", "Copies"), "files": L("Ek", "Files")}
            self.t = ttk.Treeview(tf, columns=("date", "who", "subj", "text", "n", "files"), displaycolumns=("date", "who", "n", "files", "subj", "text"), selectmode="browse")
            for c, w in (("#0", 200), ("date", 125), ("who", 150), ("subj", 250), ("text", 250), ("n", 60), ("files", 40)):
                self.t.heading(c, text=self.heads[c], command=lambda c=c: self.sort_by(c)); self.t.column(c, width=w, anchor="w", stretch=c in ("subj", "text"))
            sb = ttk.Scrollbar(tf, orient="vertical", command=self.t.yview); self.t.configure(yscrollcommand=sb.set)
            self.t.pack(side="left", fill="both", expand=True); sb.pack(side="right", fill="y")
            self.t.tag_configure("copy", foreground="#888"); self.t.tag_configure("mine", background="#EAF6EC")
            self.t.bind("<Double-1>", lambda e: self.go(e)); self.t.bind("<Return>", lambda e: self.go()); self.t.bind("<Button-3>", self.menu)
            self.sort = ("date", True); self.groups = []; self.keys = {}; self.cache = {}; self.number = None; self.loaded = False; self.job = 0

        def typed(self):
            if self.q_after:
                self.after_cancel(self.q_after)
            self.q_after = self.after(250, self.fill)

        def set_number(self, num):
            """num: bu numaranin gectigi butun mailler, eskiden yeniye (None: listeye don)."""
            self.number = num
            self.q.set("")
            if num:
                self.bar.pack_forget(); self.hbar.pack(fill="x", pady=(0, 6), before=self.info); self.hl.config(text=num); self.sort = ("date", False)
            else:
                self.hbar.pack_forget(); self.bar.pack(fill="x", pady=(0, 6), before=self.info); self.sort = ("date", True)
            self.load()

        def load(self):
            """Okuma ve kopya bulma arka planda: pencere beklemez."""
            import threading, queue
            self.loaded = True; self.job += 1
            job, num, out, cache = self.job, self.number, queue.Queue(), self.cache
            since = (dt.datetime.now() - dt.timedelta(days=self.per[self.per_v.get()])).strftime("%Y-%m-%d")
            hid = sorted(getattr(app, "hidden_stores", None) or ())
            self.info.config(text=L("Yükleniyor…", "Loading…"))
            stop = lambda: self.job != job
            def work():
                import time
                try:
                    db = ortak.connect(readonly=True)
                    try:
                        sel = "select m.id, m.k, m.received, m.sender, m.subject, m.attachments, substr(m.body, 1, 9000), coalesce(m.ben, 0) from mails m "
                        w = f" and m.store not in ({','.join('?' * len(hid))})" if hid else ""
                        if num:
                            rows = db.execute(sel + "join (select rowid from mails_fts where mails_fts match ?) f on f.rowid = m.id where 1=1" + w
                                              + f" order by m.received desc limit {self.MAX_HIST}", ['"' + ortak.norm(num) + '"'] + hid).fetchall()
                        else:
                            ids = [i for i, s in db.execute("select id, subject from mails m indexed by ix_mails_liste where received >= ? and coalesce(ben, 0) = 0" + w, [since] + hid)
                                   if ortak.num_of(s)]
                            rows = []
                            for i in range(0, len(ids), 500):
                                if stop():
                                    return
                                part = ids[i:i + 500]; rows += db.execute(sel + f"where m.id in ({','.join('?' * len(part))})", part).fetchall()
                            kinds = {}
                            for r in rows:
                                n = ortak.num_of(r[4]); kinds.setdefault(ortak.num_kind(n), set()).add(n)
                            rows = [r for r in rows if len(kinds[ortak.num_kind(ortak.num_of(r[4]))]) >= self.MIN_SERIES]
                    finally:
                        db.close()
                    res = []
                    for i, g in enumerate(ortak.group_copies(rows, app.ai_closing, cache, stop)):
                        if stop():
                            return
                        if i % 10 == 0:
                            time.sleep(0.001)        # pencereye yol ver
                        # gosterilecek kopya: insanin/ortak kutunun gonderdigi ilk mail; sadece bildirim varsa o
                        ms = g["mails"]; m = next((x for x in ms if not ortak.AUTO_SENDER.search(x[3] or "")), ms[0])
                        res.append({"num": ortak.num_of(m[4]), "main": m[:6], "ben": m[7], "text": ortak.snippet(m[4], m[6], app.ai_closing),
                                    "files": max(len(ortak.files_of(x[5])) for x in ms), "mails": [x[:6] for x in ms], "date": ms[0][2] or ""})
                    out.put((res, ""))
                except Exception as e:
                    out.put(([], str(e)))
            def poll():
                if stop() or not self.winfo_exists():
                    return
                try:
                    res, err = out.get_nowait()
                except queue.Empty:
                    self.after(60, poll); return
                self.groups = res; self.fill(err)
            threading.Thread(target=work, daemon=True).start(); self.after(30, poll)

        def shown(self):
            q = ortak.norm(self.q.get().strip()).split(); k = self.kind.get().rsplit(" (", 1)[0]
            gs = [g for g in self.groups if (self.number or self.kind.get() == self.all_kinds or ortak.num_kind(g["num"]) == k)
                  and all(x in ortak.norm(f"{g['main'][3]} {g['main'][4]} {g['text']}") for x in q)]
            key = {"#0": lambda g: g["num"], "date": lambda g: g["date"], "who": lambda g: ortak.norm(g["main"][3]), "subj": lambda g: ortak.norm(self.subj(g["main"][4])),
                   "text": lambda g: ortak.norm(g["text"]), "n": lambda g: len(g["mails"]), "files": lambda g: g["files"]}[self.sort[0]]
            return sorted(sorted(gs, key=lambda g: g["date"], reverse=self.sort[1]), key=key, reverse=self.sort[1])

        def subj(self, s):
            """Konu: numara ayri sutunda oldugu icin tekrar yazilmaz; cevap/iletme isareti kalir."""
            m = ortak.NUM.search(s or "")
            if not m:
                return s or ""
            rest = s[m.end():].strip(" :-–")
            return ("↩ " if ortak._REPLY.search(s) else "") + (rest or s)

        def fill(self, err=""):
            self.q_after = None
            if err:
                self.info.config(text=L("Okunamadı: ", "Could not read: ") + err); return
            cnt = {}
            for g in self.groups:
                cnt.setdefault(ortak.num_kind(g["num"]), set()).add(g["num"])
            cur = self.kind.get().rsplit(" (", 1)[0]
            vals = [self.all_kinds] + [f"{k} ({len(v)})" for k, v in sorted(cnt.items(), key=lambda x: -len(x[1])) if k]
            self.kcb["values"] = vals
            if not self.number:
                self.kind.set(next((v for v in vals[1:] if v.rsplit(" (", 1)[0] == cur), self.all_kinds))
            self.t.delete(*self.t.get_children()); self.keys = {}
            gs = self.shown()
            for i, g in enumerate(gs):
                m, n = g["main"], len(g["mails"]); iid = f"g{i}"; self.keys[iid] = (m[1], m[4])
                self.t.insert("", "end", iid=iid, text=g["num"] or "-", values=(g["date"], name_of(m[3]), self.subj(m[4]), g["text"], n if n > 1 else "", g["files"] or ""),
                              tags=("mine",) if g["ben"] else ())
                if n > 1:
                    for j, x in enumerate(g["mails"]):
                        self.keys[f"{iid}.{j}"] = (x[1], x[4])
                        self.t.insert(iid, "end", iid=f"{iid}.{j}", text=L("kopya", "copy"), values=(x[2], name_of(x[3]), x[4], "", "", ""), tags=("copy",))
            tot = sum(len(g["mails"]) for g in gs)
            t = L(f"{len(gs)} ayrı mail  ·  {tot - len(gs)} kopya gizlendi", f"{len(gs)} different mails  ·  {tot - len(gs)} copies folded")
            if self.number and gs:
                ds = sorted(g["date"][:10] for g in gs); f = lambda d: f"{d[8:10]}.{d[5:7]}.{d[:4]}"
                t = L("İlk: ", "First: ") + f(ds[0]) + "  ·  " + L("Son: ", "Last: ") + f(ds[-1]) + "  ·  " + t
                if tot >= self.MAX_HIST:
                    t += L(f"  ·  sadece en yeni {self.MAX_HIST} mail", f"  ·  newest {self.MAX_HIST} mails only")
            self.info.config(text=t)
            for c, txt in self.heads.items():
                self.t.heading(c, text=txt + ((" ▼" if self.sort[1] else " ▲") if c == self.sort[0] else ""))

        def sort_by(self, c):
            self.sort = (c, not self.sort[1] if self.sort[0] == c else c in ("date", "n", "files")); self.fill()

        def go(self, e=None):
            iid = self.t.identify_row(e.y) if e else (self.t.selection() or ("",))[0]
            if iid in self.keys:
                app.reveal_mail(self.keys[iid][0]); return "break"

        def menu(self, e):
            iid = self.t.identify_row(e.y)
            if iid not in self.keys:
                return
            self.t.selection_set(iid); k, s = self.keys[iid]; m = tk.Menu(self, tearoff=0)
            m.add_command(label=L("Maile git", "Go to the mail"), command=lambda: app.reveal_mail(k))
            for n in dict.fromkeys(x[0].upper() for x in ortak.NUM.finditer(s or "")):
                if n != self.number:
                    m.add_command(label=L("Belge geçmişi: ", "Document history: ") + n, command=lambda n=n: self.set_number(n))
            m.add_command(label=L("Numarayı kopyala", "Copy number"), command=lambda: app.copy(ortak.num_of(s)))
            m.tk_popup(e.x_root, e.y_root)

        def export(self):
            export_excel(self, L, L("Transmittal", "Transmittals"),
                         [L("Numara", "Number"), L("Tarih", "Date"), L("Kimden", "From"), L("Konu", "Subject"), L("Ne diyor", "What it says"), L("Kopya", "Copies"), L("Ek", "Files")],
                         [[g["num"], g["date"], name_of(g["main"][3]), self.subj(g["main"][4]), g["text"], len(g["mails"]), g["files"]] for g in self.shown()], app.me_name())

    # ======================================================== EKLER
    class FilesPanel(ttk.Frame):
        """Maillerdeki ek dosyalar: ad, gonderen, tarih. Dosyanin kendisi saklanmaz; cift tik maile gider."""
        MAX_ROWS = 1500
        KINDS = (("Excel", r"xls[xmb]?|csv"), ("PDF", r"pdf"), ("Word", r"doc[xm]?|rtf"), ("Zip", r"zip|rar|7z"))

        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            panel_title(self, L("Ekler", "Attachments"), L("Maillerle gelen dosyalar. İmza resimleri gizlidir.\nAynı dosya birkaç kez geldiyse en yenisi görünür.\nÇift tık: maile git, dosyayı Outlook'ta açarsın.",
                                                       "Files that came with mails. Signature images are hidden.\nIf the same file came several times, the newest is shown.\nDouble-click: go to the mail, open the file in Outlook."))
            bar = ttk.Frame(self); bar.pack(fill="x", pady=(0, 6))
            ttk.Label(bar, text=L("Ara:", "Search:")).pack(side="left")
            self.q = tk.StringVar(); self.q_after = None; self.q.trace_add("write", lambda *a: self.typed())
            ttk.Entry(bar, textvariable=self.q, width=30).pack(side="left", padx=(4, 10))
            self.kind = tk.StringVar(value="")
            for lab, v in ((L("Hepsi", "All"), ""),) + tuple((k, k) for k, _ in self.KINDS) + ((L("Diğer", "Other"), "x"),):
                ttk.Radiobutton(bar, text=lab, value=v, variable=self.kind, command=self.fill).pack(side="left", padx=4)
            self.per = {L("Son 30 gün", "Last 30 days"): 30, L("Son 90 gün", "Last 90 days"): 90, L("Son 1 yıl", "Last year"): 365, L("Tümü", "All"): 36500}
            self.per_v = tk.StringVar(value=L("Son 90 gün", "Last 90 days"))
            pc = ttk.Combobox(bar, textvariable=self.per_v, values=list(self.per), state="readonly", width=12); pc.pack(side="left", padx=(12, 8))
            pc.bind("<<ComboboxSelected>>", lambda e: self.load())
            self.one = tk.BooleanVar(value=True)
            ttk.Checkbutton(bar, text=L("aynı dosyayı bir kez göster", "show the same file once"), variable=self.one, command=self.fill).pack(side="left")
            self.info = ttk.Label(self, foreground="#555"); self.info.pack(side="bottom", anchor="w", pady=(4, 0))
            tf = ttk.Frame(self); tf.pack(fill="both", expand=True)
            self.t = tree(tf, ("file", "who", "date", "subj", "n"), {"file": L("Dosya", "File"), "who": L("Gönderen", "From"), "date": L("Tarih", "Date"),
                                                                     "subj": L("Mail konusu", "Mail subject"), "n": L("Kaç kez", "Times")},
                          {"file": 420, "who": 180, "date": 130, "subj": 460, "n": 70})
            self.t.bind("<Double-1>", lambda e: self.go(self.t.identify_row(e.y))); self.t.bind("<Return>", lambda e: self.go((self.t.selection() or ("",))[0]))
            self.rows = []; self.keys = []; self.loaded = False

        def typed(self):
            if self.q_after:
                self.after_cancel(self.q_after)
            self.q_after = self.after(250, self.fill)

        def load(self):
            self.loaded = True
            hid = sorted(getattr(app, "hidden_stores", None) or ())
            since = (dt.datetime.now() - dt.timedelta(days=self.per[self.per_v.get()])).strftime("%Y-%m-%d")
            self.config(cursor="watch"); self.update_idletasks()
            try:
                self.rows = []
                for k, rec, snd, sub, att in self.db.execute("select k, received, sender, subject, attachments from mails where received >= ? and attachments <> ''"
                                                             + (f" and store not in ({','.join('?' * len(hid))})" if hid else "") + " order by received desc", [since] + hid):
                    self.rows += [(f, k, rec, snd, sub) for f in ortak.files_of(att)]
            finally:
                self.config(cursor="")
            self.fill()

        def kind_of(self, f):
            e = f.rsplit(".", 1)[-1].lower()
            return next((k for k, rx in self.KINDS if re.fullmatch(rx, e)), "x")

        def fill(self):
            self.q_after = None
            q = ortak.norm(self.q.get().strip()).split(); kd = self.kind.get()
            rows = [r for r in self.rows if (not kd or self.kind_of(r[0]) == kd) and (not q or all(x in ortak.norm(f"{r[0]} {r[3]} {r[4]}") for x in q))]
            cnt = {}
            for r in rows:
                cnt[r[0].lower()] = cnt.get(r[0].lower(), 0) + 1
            if self.one.get():
                seen = set(); rows = [r for r in rows if not (r[0].lower() in seen or seen.add(r[0].lower()))]
            self.t.delete(*self.t.get_children()); self.keys = [r[1] for r in rows[:self.MAX_ROWS]]
            for i, (f, k, rec, snd, sub) in enumerate(rows[:self.MAX_ROWS]):
                n = cnt[f.lower()]; self.t.insert("", "end", iid=str(i), values=(f, name_of(snd), rec, sub, n if n > 1 else ""))
            resort(self.t)
            self.info.config(text=f"{len(rows)} " + L("dosya", "files") + (L(f"  ·  ilk {self.MAX_ROWS} gösteriliyor, aramayı daralt", f"  ·  first {self.MAX_ROWS} shown, narrow the search") if len(rows) > self.MAX_ROWS else ""))

        def go(self, iid):
            if iid:
                app.reveal_mail(self.keys[int(iid)])

    # ======================================================== BUGUN (sabah ozeti + son 7 gun)
    class TodayPanel(ttk.Frame):
        """Gunun ozeti: yeni ozel mailler, cevap bekleyenler, bugunun isleri, son 7 gunun sayilari. Sadece gosterir."""
        MAX = 12

        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db; self.loaded = False
            panel_title(self, L("Bugün", "Today"), L("Günün ilk açılışında kendiliğinden gelir.\nSatıra tıkla: maile git. Başlığa tıkla: listenin tamamı.",
                                                  "Opens by itself the first time each day.\nClick a line: go to the mail. Click a heading: the whole list."))
            bar = ttk.Frame(self); bar.pack(fill="x", pady=(0, 6))
            ttk.Button(bar, text=L("▶ Cevap bekleyenlere tek tek bak", "▶ Go through awaiting mails one by one"), command=self.one_by_one).pack(side="left")
            ttk.Button(bar, text="↻", width=3, command=self.load).pack(side="left", padx=8)
            tf = ttk.Frame(self); tf.pack(fill="both", expand=True)
            t = self.t = tk.Text(tf, wrap="none", font=("Segoe UI", 10), padx=14, pady=10, cursor="arrow", relief="flat", spacing1=2, spacing3=2)
            sb = ttk.Scrollbar(tf, orient="vertical", command=t.yview); t.configure(yscrollcommand=sb.set, state="disabled", tabs=("110", "300"))
            t.pack(side="left", fill="both", expand=True); sb.pack(side="right", fill="y")
            t.tag_configure("h", font=("Segoe UI", 12, "bold"), foreground="#12365E", spacing1=14, spacing3=4)
            t.tag_configure("day", font=("Segoe UI", 11), foreground="#555"); t.tag_configure("dim", foreground="#888")
            t.tag_configure("late", foreground="#C0392B"); t.tag_configure("bar", foreground="#7FA8DB")
            for g in ("ln", "hl"):
                t.tag_bind(g, "<Enter>", lambda e: t.config(cursor="hand2")); t.tag_bind(g, "<Leave>", lambda e: t.config(cursor="arrow"))

        def since(self):
            """Yeni gunde: ozete en son baktigim andan beri. Ayni gun icinde sinir degismez, liste kaybolmaz."""
            now = dt.datetime.now(); day = f"{now:%Y-%m-%d}"
            if app.meta("summary_day") != day:
                last = app.meta("summary_at") or (now - dt.timedelta(days=3 if now.weekday() == 0 else 1)).strftime("%Y-%m-%d 00:00")
                low = (now - dt.timedelta(days=14)).strftime("%Y-%m-%d 00:00")       # uzun tatil: en fazla 14 gun
                app.set_meta("summary_since", max(last, low)); app.set_meta("summary_day", day)
                app.set_meta("summary_at", f"{now:%Y-%m-%d %H:%M}")
            return app.meta("summary_since")

        def one_by_one(self):
            app.sort_col, app.sort_desc = "tarih", True; app.nav.selection_set("bekleyen"); app.root.update_idletasks()
            app.root.after(80, app.focus_start)

        def load(self):
            self.loaded = True
            db, t, today = self.db, self.t, app.today(); since = self.since(); y = t.yview()[0]
            hid = sorted(getattr(app, "hidden_stores", None) or ()); hw = f" and m.store not in ({','.join('?' * len(hid))})" if hid else ""
            t.config(state="normal"); t.delete("1.0", "end")
            for g in t.tag_names():
                if g.startswith(("k_", "v_")):
                    t.tag_delete(g)
            def head(text, view=None):
                tags = ("h",)
                if view:
                    tags = ("h", "hl", "v_" + view); t.tag_bind("v_" + view, "<Button-1>", lambda e: app.nav.selection_set(view)); text += "  ▸"
                t.insert("end", text + "\n", tags)
            def row(k, when, who, subj, extra=""):
                i = f"k_{t.index('end-1c')}"
                who = re.sub(r"\s*\(.*", "", who) or who; subj = subj or "-"        # firma parantezi sutuna sigmiyor
                t.insert("end", f"{when}\t{who[:22]}\t{subj[:85] + ('…' if len(subj) > 85 else '')}", ("ln", i)); t.insert("end", extra + "\n", ("late",))
                t.tag_bind(i, "<Button-1>", lambda e: app.reveal_mail(k))
            def more(n):
                if n > self.MAX:
                    t.insert("end", L(f"… {n - self.MAX} mail daha\n", f"… {n - self.MAX} more\n"), ("dim",))
            sh = lambda d: f"{d[8:10]}.{d[5:7]} {d[11:16]}"
            days = L("Pazartesi Salı Çarşamba Perşembe Cuma Cumartesi Pazar", "Monday Tuesday Wednesday Thursday Friday Saturday Sunday").split()
            d = dt.date.today()
            t.insert("end", f"{d:%d.%m.%Y} {days[d.weekday()]}  ·  " + L(f"{sh(since)} gününden beri gelenler\n", f"new since {sh(since)}\n"), ("day",))
            # 1 yeni ozel mailler (iki kutuya dusen ayni mail bir kez)
            rows, seen = [], set()
            for r in db.execute("select m.k, m.received, m.sender, m.subject from mails m where m.received > ? and m.onem <> '' and coalesce(m.ben, 0) = 0 and "
                                + app.AWAKE + hw + " order by m.received desc", [since, today] + hid).fetchall():
                if r[1:] not in seen and not ortak.AUTO_SUBJECT.search(r[3] or ""):      # otomatik yanitlar haric
                    seen.add(r[1:]); rows.append(r)
            head(L(f"★ Sana özel yeni mailler ({len(rows)})", f"★ New personal mails ({len(rows)})"), "onem")
            for r in rows[:self.MAX]:
                row(r[0], sh(r[1]), name_of(r[2]), r[3])
            more(len(rows))
            if not rows:
                t.insert("end", L("Yeni özel mail yok\n", "No new personal mail\n"), ("dim",))
            # 2 cevap bekleyenler, en eskisi ustte
            w, a = app.view_where("bekleyen")
            rows = db.execute("select m.k, m.received, m.sender, m.subject from mails m where " + " and ".join(f"({c})" for c in w) + hw + " order by m.received", a + hid).fetchall()
            head(L(f"↩ Cevabını bekleyenler ({len(rows)})", f"↩ Awaiting your reply ({len(rows)})"), "bekleyen")
            for r in rows[:self.MAX]:
                n = (d - dt.date.fromisoformat(r[1][:10])).days
                row(r[0], sh(r[1]), name_of(r[2]), r[3], L(f"   {n} gündür", f"   {n} days") if n > 1 else "")
            more(len(rows))
            if not rows:
                t.insert("end", L("Bekleyen yok 🎉\n", "Nothing waiting 🎉\n"), ("dim",))
            # 3 bugunun isleri: gunu gelen aksiyonlar + bugune ertelenenler
            acts = db.execute("select a.k, a.due, coalesce(m.sender, ''), coalesce(nullif(a.note, ''), m.subject, '') from actions a left join mails m on m.k = a.k "
                              "where a.done = 0 and a.due <> '' and a.due <= ? order by a.due", (today,)).fetchall()
            snz = db.execute("select s.k, s.until, m.sender, m.subject from snoozed s join mails m on m.k = s.k where s.until <= ? and s.until > ? order by s.until",
                             (today, (d - dt.timedelta(days=7)).isoformat())).fetchall()
            head(L(f"⚑ Bugünün işleri ({len(acts) + len(snz)})", f"⚑ Due today ({len(acts) + len(snz)})"), "actions")
            for r in acts:
                row(r[0], show_date(r[1])[:5], name_of(r[2]), r[3], L("   gecikti", "   overdue") if r[1] < today else "")
            for r in snz:
                row(r[0], "🕒 " + show_date(r[1])[:5], name_of(r[2]), r[3])
            if not acts and not snz:
                t.insert("end", L("Bugüne iş yok\n", "Nothing due today\n"), ("dim",))
            # 4 geri kalanlar tek satir
            rest = db.execute("select m.subject from mails m indexed by ix_mails_liste where m.received > ? and coalesce(m.ben, 0) = 0 and coalesce(m.onem, '') = ''" + hw, [since] + hid).fetchall()
            nums = {ortak.num_of(r[0]) for r in rest} - {""}
            t.insert("end", "\n" + L(f"Bunların dışında {len(rest)} mail geldi, {len(nums)} ayrı transmittal/belge numarası var.\n",
                                     f"Besides these, {len(rest)} mails arrived with {len(nums)} different transmittal/document numbers.\n"), ("dim",))
            self.week(t, d, hw, hid)
            t.config(state="disabled"); t.yview_moveto(y)

        def week(self, t, d, hw, hid):
            """Son 7 gun, onceki 7 gunle karsilastirmali."""
            a, b = (d - dt.timedelta(days=6)).isoformat(), (d - dt.timedelta(days=13)).isoformat()
            per, who = {}, {}; cur = [0, 0, 0]; prev = 0
            for rec, snd, ben, onem in self.db.execute("select m.received, m.sender, coalesce(m.ben, 0), coalesce(m.onem, '') from mails m indexed by ix_mails_liste where m.received >= ?" + hw, [b] + hid).fetchall():
                if rec < a:
                    prev += not ben; continue
                if ben:
                    cur[2] += 1; continue
                cur[0] += 1; cur[1] += bool(onem); per[rec[:10]] = per.get(rec[:10], 0) + 1
                if not ortak.is_quiet(snd):
                    who[name_of(snd)] = who.get(name_of(snd), 0) + 1
            t.insert("end", L("Son 7 gün", "Last 7 days") + "\n", ("h",))
            t.insert("end", L(f"{cur[0]} mail geldi (önceki 7 gün {prev})  ·  {cur[1]} tanesi sana özel  ·  sen {cur[2]} gönderdin\n",
                              f"{cur[0]} mails received (previous 7 days {prev})  ·  {cur[1]} personal  ·  you sent {cur[2]}\n"))
            top = sorted(who.items(), key=lambda x: -x[1])[:5]
            if top:
                t.insert("end", L("En çok yazanlar: ", "Most mails from: ") + ",  ".join(f"{n} ({c})" for n, c in top) + "\n")
            hi = max(per.values(), default=0); nm = L("Pzt Sal Çar Per Cum Cmt Paz", "Mon Tue Wed Thu Fri Sat Sun").split()
            for i in range(6, -1, -1):
                x = d - dt.timedelta(days=i); c = per.get(x.isoformat(), 0)
                t.insert("end", f"{nm[x.weekday()]} {x:%d.%m}\t"); t.insert("end", "█" * (round(24 * c / hi) if hi else 0), ("bar",)); t.insert("end", f" {c}\n")

    # ======================================================== YAZISMALAR
    class LettersPanel(ttk.Frame):
        """Mektup, resmi e-posta, transmittal, TQ...: hangi yazi hangisine cevap. Bir konu = ust yazi + altinda cevaplari."""
        KINDS = {"letter": L("Mektup", "Letter"), "email": L("Resmi e-posta", "Official e-mail"), "transmit": L("Transmittal", "Transmittal"),
                 "tq": "TQ", "rfi": "RFI", "ncr": "NCR", "mom": L("Tutanak (MOM)", "Minutes (MOM)"), "gc": L("Genel yazışma", "General corr."),
                 "te": L("Belge transmittalı", "Doc. transmittal")}

        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            panel_title(self, L("Yazışmalar", "Correspondence"), L(
                "Hangi yazı hangisine cevap: mail konusundaki ve metindeki numaralardan bulunur.\n\ncevap = karşı taraf bu yazıya cevap vermiş\ndevamı = aynı taraf kendi yazısını sürdürmüş\nilgili = metinde sadece anılmış, cevap olmayabilir\n\n"
                "“Cevabı bulunamadı” kesin cevapsız demek değildir: cevap sana gelmemiş ya da numara sadece PDF'te yazıyor olabilir.\n\nÇift tık: maile git. Sağ tık: diğer işlemler.",
                "Which letter answers which: found from the numbers in the subject and text of the mails.\n\nreply = the other side answered this letter\nfollow-up = the same side continued its own letter\nrelated = only mentioned in the text, may not be a reply\n\n"
                "“No reply found” does not prove there is none: it may not have reached you, or the number may only be in the PDF.\n\nDouble-click: go to the mail. Right-click: more."))
            every = L("Tümü", "All"); self.every = every
            b1 = ttk.Frame(self); b1.pack(fill="x", pady=(0, 4)); b2 = ttk.Frame(self); b2.pack(fill="x", pady=(0, 6))
            def combo(bar, label, vals, width, first):
                v = tk.StringVar(value=first); ttk.Label(bar, text=label).pack(side="left")
                c = ttk.Combobox(bar, textvariable=v, values=vals, state="readonly", width=width); c.pack(side="left", padx=(4, 10))
                c.bind("<<ComboboxSelected>>", lambda e: self.fill()); return v, c
            ttk.Label(b1, text=L("Ara:", "Search:")).pack(side="left")
            self.q = tk.StringVar(); self.q_after = None; self.q.trace_add("write", lambda *a: self.typed())
            ttk.Entry(b1, textvariable=self.q, width=28).pack(side="left", padx=(4, 10))
            self.kind, self.kcb = combo(b1, L("Tür:", "Type:"), [every], 24, every)
            self.states = {every: "", L("Cevabı bulunamayanlar", "No reply found"): "open", L("Son günü geçmiş, cevabı bulunamayan", "Past due, no reply found"): "due",
                           L("Birbirine bağlı olanlar", "Linked ones"): "chain"}
            self.state, self.scb = combo(b1, L("Durum:", "Status:"), list(self.states), 32, every)
            self.side, self.pcb = combo(b2, L("Yazan taraf:", "Written by:"), [every], 10, every)
            self.per = {L("Son 30 gün", "Last 30 days"): 30, L("Son 90 gün", "Last 90 days"): 90, L("Son 1 yıl", "Last year"): 365, L("Tüm zamanlar", "All time"): 0}
            self.per_v, _ = combo(b2, L("Dönem:", "Period:"), list(self.per), 13, L("Son 90 gün", "Last 90 days"))
            ttk.Button(b2, text="↻", width=3, command=self.load).pack(side="left")
            ttk.Button(b2, text=L("Hepsini aç", "Expand all"), command=lambda: self.expand(True)).pack(side="left", padx=(8, 0))
            ttk.Button(b2, text=L("Kapat", "Collapse"), command=lambda: self.expand(False)).pack(side="left", padx=(4, 0))
            ttk.Button(b2, text=L("Excel'e aktar", "Export to Excel"), command=self.export).pack(side="left", padx=8)
            self.info = ttk.Label(self, foreground="#555"); self.info.pack(side="bottom", anchor="w", pady=(4, 0))
            tf = ttk.Frame(self); tf.pack(fill="both", expand=True)
            self.heads = {"#0": L("Yazı", "Letter"), "date": L("Tarih", "Date"), "last": L("Son hareket", "Last activity"), "side": L("Kimden → kime", "From → to"), "kind": L("Tür", "Type"),
                          "state": L("Durum", "Status"), "title": L("Konu", "Subject")}
            self.t = ttk.Treeview(tf, columns=("date", "last", "side", "kind", "state", "title"), selectmode="browse")
            for c, w in (("#0", 295), ("date", 95), ("last", 105), ("side", 135), ("kind", 125), ("state", 195), ("title", 260)):
                self.t.heading(c, text=self.heads[c]); self.t.column(c, width=w, minwidth=60, anchor="w", stretch=c == "title")
            sb = ttk.Scrollbar(tf, orient="vertical", command=self.t.yview); self.t.configure(yscrollcommand=sb.set)
            sb.pack(side="right", fill="y"); self.t.pack(side="left", fill="both", expand=True)
            self.t.tag_configure("late", foreground="#C62828"); self.t.tag_configure("ok", foreground="#2E7D32")
            self.t.tag_configure("other", foreground="#888")
            self.t.bind("<Double-1>", self.go); self.t.bind("<Return>", lambda e: self.go()); self.t.bind("<Button-3>", self.menu)
            self.it, self.rows, self.loaded, self.job, self.stale = {}, [], False, 0, False

        def typed(self):
            if self.q_after:
                self.after_cancel(self.q_after)
            self.q_after = self.after(250, self.fill)

        def load(self):
            """Okuma arka planda. Ilk sefer butun numarali mailler okunur, sonra sadece yeniler."""
            import threading, queue
            self.loaded, self.stale = True, False; self.job += 1
            job, out, hid = self.job, queue.Queue(), set(getattr(app, "hidden_stores", None) or ())
            stop = lambda: self.job != job
            self.info.config(text=L("Yükleniyor…", "Loading…"))
            def work():
                try:
                    db = ortak.connect()
                    try:
                        if not ortak.let_read(db, lambda a, b: out.put(("p", a, b)), stop):
                            return
                        js = dict(db.execute("select k, j from letters where j <> ''"))
                        rows = [(k, r, s, js[k]) for r, s, k, st in db.execute("select received, sender, k, store from mails indexed by ix_mails_liste order by received")
                                if k in js and st not in hid]
                    finally:
                        db.close()
                    out.put(("ok", ortak.let_build(rows)))
                except Exception as e:
                    out.put(("err", str(e)))
            def poll():
                if stop() or not self.winfo_exists():
                    return
                try:
                    while True:
                        m = out.get_nowait()
                        if m[0] == "p":
                            self.info.config(text=L(f"İlk hazırlık: {m[1]} / {m[2]} mail okundu…", f"First preparation: {m[1]} / {m[2]} mails read…")); continue
                        if m[0] == "err":
                            self.info.config(text=L("Okunamadı: ", "Could not read: ") + m[1])
                        else:
                            self.it = m[1]; self.fill()
                        return
                except queue.Empty:
                    self.after(80, poll)
            threading.Thread(target=work, daemon=True).start(); self.after(30, poll)

        def overdue(self, e):
            return bool(e["due"]) and not e["answered"] and e["due"] < f"{dt.date.today():%Y-%m-%d}"

        def is_open(self, e):
            """Karsi tarafin cevabi beklenen, zinciri baslatan yazi (tutanaklar ve cevaplar haric)."""
            return not e["answered"] and e["how"] != "reply" and e["kind"] not in ("mom", "te")

        def threads(self):
            """Donus: [(ust yazi, uyanlar)], en son hareket eden konu ustte."""
            it, q = self.it, ortak.norm(self.q.get().strip()).split()
            kind = next((k for k, v in self.KINDS.items() if v == self.kind.get().rsplit(" (", 1)[0]), "")
            state, side = self.states[self.state.get()], self.side.get(); side = "" if side == self.every else side
            days = self.per[self.per_v.get()]; since = f"{dt.date.today() - dt.timedelta(days=days):%Y-%m-%d}" if days else ""
            self.counts, self.lasts, res = {}, {}, []
            for r in (e for e in it.values() if not e["up"]):
                fam, st = [], [r]
                while st:
                    e = st.pop(); fam.append(e); st += [it[x] for x in e["kids"]]
                last = self.lasts[r["id"]] = max(e["date"] for e in fam)
                if last < since or (len(fam) == 1 and (r["kind"] == "te" or state == "chain")):
                    continue
                hit = set()
                for e in fam:
                    if side and e["from"] != side or state == "open" and not self.is_open(e) or state == "due" and not self.overdue(e):
                        continue
                    if q:
                        t = ortak.norm(" ".join(e["nums"]) + " " + e["title"])
                        if not all(w in t for w in q):
                            continue
                    self.counts[e["kind"]] = self.counts.get(e["kind"], 0) + 1
                    if not kind or e["kind"] == kind:
                        hit.add(e["id"])
                if hit:
                    res.append((last, r, hit))
            res.sort(key=lambda x: x[0], reverse=True)
            return [(r, h) for _, r, h in res]

        def status(self, e):
            f = lambda d: f"{d[8:10]}.{d[5:7]}.{d[:4]}"
            if e["answered"]:
                return "✓ " + L("cevap: ", "reply: ") + f(min(self.it[x]["date"] for x in e["kids"] if self.it[x]["how"] == "reply")), "ok"
            if e["due"]:
                return ("⏰ " if self.overdue(e) else "") + L("son gün ", "due ") + f(e["due"]), "late" if self.overdue(e) else ""
            return (L("cevabı bulunamadı", "no reply found") if self.is_open(e) else ""), ""

        def values(self, e):
            f = lambda d: f"{d[8:10]}.{d[5:7]}.{d[:4]}"
            return (f(e["date"]), f(self.lasts[e["id"]]) if e["kids"] and e["id"] in self.lasts else "", (e["from"] or "?") + (" → " + e["to"] if e["to"] else ""), self.KINDS[e["kind"]], self.status(e)[0], e["title"])

        def label(self, e):
            how = {"reply": L("cevap", "reply"), "next": L("devamı", "follow-up"), "ref": L("ilgili", "related")}.get(e["how"], "")
            return (f"↳ {how}  " if how else "") + self.short(e["nums"])

        def short(self, ns):
            """Ilk numara tam, digerleri kisa: AB-LETTER-000012 · L-0034"""
            ns = sorted(ns, key=lambda n: bool(ortak._PARTY.match(n)))
            rest = ["-".join(n.rsplit("-", 2)[-2:]) if ortak._PARTY.match(n) else n for n in ns[1:]]
            rest = [n for n in rest if "-" in n and not n.startswith("TRANSMIT")]
            rest.sort(key=len)
            return " · ".join(ns[:1] + rest[:1]) + (f"  +{len(ns) - 2}" if len(ns) > 2 else "")

        MAX = 1500

        def fill(self):
            self.q_after = None
            sel = self.t.selection(); opened = {i for i in self.t.get_children() if self.t.item(i, "open")}
            old = {r["id"] for r, _ in self.rows}
            self.pcb["values"] = [self.every] + sorted({e["from"] for e in self.it.values() if e["from"] and e["kind"] != "te"})
            self.rows = self.threads(); cur = self.kind.get().rsplit(" (", 1)[0]
            vals = [self.every] + [f"{v} ({self.counts[k]})" for k, v in self.KINDS.items() if self.counts.get(k)]
            self.kcb["values"] = vals
            if cur != self.every:
                self.kind.set(next((v for v in vals[1:] if v.rsplit(" (", 1)[0] == cur), f"{cur} (0)"))
            self.t.delete(*self.t.get_children())
            narrowed = bool(self.q.get().strip()) or self.state.get() != self.every or self.side.get() != self.every or cur != self.every
            def add(e, parent, hit):
                tag = "other" if e["id"] not in hit else self.status(e)[1]
                op = (e["id"] in opened) if e["id"] in old and not narrowed else narrowed and len(hit) < 40 and hit != {e["id"]}
                self.t.insert(parent, "end", iid=e["id"], text=self.label(e), values=self.values(e), tags=(tag,) if tag else (), open=op or bool(parent))
                for x in e["kids"]:
                    add(self.it[x], e["id"], hit)
            for r, hit in self.rows[:self.MAX]:
                add(r, "", hit)
            if sel and self.t.exists(sel[0]):
                self.t.selection_set(sel[0]); self.t.see(sel[0])
            n = sum(len(h) for _, h in self.rows); links = sum(1 for r, _ in self.rows if r["kids"])
            t = L(f"{len(self.rows)} konu  ·  {n} yazı  ·  {links} konuda bağlı yazı var", f"{len(self.rows)} topics  ·  {n} letters  ·  {links} topics with linked letters")
            if len(self.rows) > self.MAX:
                t += L(f"  ·  en yeni {self.MAX} konu gösteriliyor", f"  ·  newest {self.MAX} topics shown")
            self.info.config(text=t)

        def show_number(self, num):
            """Baska ekrandan: bu numaranin zinciri."""
            self.kind.set(self.every); self.state.set(self.every); self.side.set(self.every); self.per_v.set(list(self.per)[-1]); self.q.set(num)
            if not self.loaded or self.stale:
                self.load()

        def expand(self, on):
            def go(i):
                self.t.item(i, open=on)
                for c in self.t.get_children(i):
                    go(c)
            for i in self.t.get_children():
                go(i)

        def go(self, e=None):
            iid = self.t.identify_row(e.y) if e else (self.t.selection() or ("",))[0]
            if iid in self.it:
                app.reveal_mail(self.main_mail(self.it[iid])); return "break"

        def main_mail(self, e):
            """Yazinin kendisi: insandan gelen ilk mail; yoksa ilk bildirim."""
            return next((k for k, _, s in e["mails"] if not ortak.AUTO_SENDER.search(s)), e["mails"][0][0])

        def menu(self, ev):
            iid = self.t.identify_row(ev.y)
            if iid not in self.it:
                return
            self.t.selection_set(iid); e = self.it[iid]; m = tk.Menu(self, tearoff=0); self.last_menu = m
            m.add_command(label=L("Maile git", "Go to the mail"), command=lambda: app.reveal_mail(self.main_mail(e)))
            for n in e["nums"][:3]:
                m.add_command(label=L("Bütün mailleri: ", "All its mails: ") + n, command=lambda n=n: app.open_history(n))
            rel = [q for q in e["refs"] if q != e["up"] and q in self.it]
            if rel:
                s = tk.Menu(m, tearoff=0); m.add_cascade(label=L("Andığı diğer yazılar", "Other letters it mentions"), menu=s)
                for q in rel[:15]:
                    s.add_command(label=f"{' / '.join(self.it[q]['nums'][:2])}  {self.it[q]['title'][:50]}", command=lambda q=q: app.reveal_mail(self.main_mail(self.it[q])))
            m.add_separator()
            m.add_command(label=L("Numarayı kopyala", "Copy number"), command=lambda: app.copy(" / ".join(e["nums"])))
            m.tk_popup(ev.x_root, ev.y_root)

        def export(self):
            out = []
            def add(e, lv, no):
                up = self.it.get(e["up"]) if e["up"] else None
                out.append([no, "    " * lv + " / ".join(e["nums"])] + list(self.values(e)) + [self.label(e).split("  ")[0].strip("↳ ") if up else "", " / ".join(up["nums"]) if up else ""])
                for x in e["kids"]:
                    add(self.it[x], lv + 1, no)
            for i, (r, _) in enumerate(self.rows, 1):
                add(r, 0, i)
            export_excel(self, L, L("Yazışmalar", "Correspondence"), [L("Konu no", "Topic no"), self.heads["#0"], self.heads["date"], self.heads["last"], self.heads["side"], self.heads["kind"],
                                                                         self.heads["state"], self.heads["title"], L("Bağ", "Link"), L("Bağlı olduğu yazı", "Linked to")], out, app.me_name())

    return ActionsPanel, PeoplePanel, AIPanel, GroupsPanel, DocsPanel, FilesPanel, TodayPanel, LettersPanel


# Sol menu simgeleri: kendi cizimimiz, PNG (base64). Boylar: 18 px ve 26 px (yuksek cozunurluklu ekran)
ICONS = {
    "letters": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAAAOlYYqbN0Af38xdev///8NlISrxvQycd0A//8BjH7///8dYtoNk4QEj4Avbt0NkoMQkoQOkoNBrpkQopESlYstbuIPjn/Q3vgAqqpAgvVVVf8vcN4wcOI/f/8yppMzd91Vqv8wb+BHtKMub94pa9zl/90vatUkbdoA/wAAv794oOmHr/MAqlWduvWY2MKa1Mm4zvOq///D1/gAjY0/f78Af/8AfW8AAP8ALTwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQ/hSLAAAAQHRSTlMA/P0C/gO7/f0B+i79hv5MNU18+/8aSDL/A/8DipEE/w8Dqf++jDwrBwEEd0AD/JP/sgPCCQQCOQERAAAAAAAAj8jNrgAAAK1JREFUeNp1kNcOgzAMRZ3GbiHsUWbp3nuP//+xpgEheOh5ie7RdSQbAHhFyuEv+sHvVrhQ9byQlYTsvimVxWr6oCvlNxRdqaFsYYuPjFQPilEQBEvDUM5VnXPSU9yI5IexxcQs6SjMbCcHtxCH4nQ0NQUupEq5x15Gz9RUDQdScXA9aKsfD7pkiCgNRuWanID2kTNHLFbwbl5gPUUHhnWkSS5D4Tzz9p0AxvL5AhB5CmhOrqo1AAAAAElFTkSuQmCC",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEXZ6fYvbt4dZeEamYs5cuVOnexYj+11n+lVVarh7fyq//8NkIIAAP8AiHkNkX+s3dAwcuX//78A/wAAf78AVVUAeWwAAAAOlYYubt0Af38wdOgNk4Qycd4cYtoNkoQA//////8Ai3wOlYUubt0/f78ubd2eufYRlIWz4dP///8NkoIAqqr///+oxPwtbNXk7f/1+v8Af/////8PpZQvcN1VVf8PlYVbtqp/f/+dwP2qqv+MzMOJrez///9/v79+rf8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEGssyAAAAQHRSTlPnZf/+BAWe/wNWAyUBnzr/owQBBANcAP7+Avu5/PzPAQL+k6cE3v9m/jBVA5P/Lv7/AkX/bAMY8gL/A/+/oAj/3M7nCwAAAP1JREFUeNqtktlWwjAQhgOIqKiAy7QZlrZJUbtBZUdR3/+tnKQlXQ7c8Z2TXOTLfzKZhMFZGI0o4iXKyjmbciAcFoiN2coiCK0Sy8nGecoVh4lVIQRuzqqp94sr99d13ZryFNarjpBjL0Z5294HweKfOA7IFffyvtPkTZEk+z0jp7rxKCjYaqWd5vgIHuCGzqKCBKW2c3tkwNFAd55zUg+LuV2A0+dMgVgKCNKK8nM1FODUUpkC6FKtAauoXa6ozC+I/5qIqAViA9qZUl3bwe21lNJGivRXtJkVD36v5wZFpPk2R+789foKZqT8dk1plJPgn1K0OlvB50mllxX/YRNDhcLd3WIAAAAASUVORK5CYII="),
    "today": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAADoogDrpADooQD//wD/fwD+tgD/AADrpADXmgD4qADqowB/fwCqqgD/vwD/mQDaowDijQDUfwC/fwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAC2kmTGAAAAQHRSTlMAtfqLAQL/AcoKBnMCAwQFDgkGBAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAnQblwQAAAJhJREFUeNp1UFEWgyAMSyhVCoq63f+uK4jTjy0fvDaleWmAjhm2+3NjgYJE9uKLGBESchztvCZBfZO6QdLatjXKJOfUi6jt1wIRLWQxEfTdVQ3gFMJEYMt5qBdnnCunvjExM3TQSBqyUzaodLT5r0Wo1iGfgHqbeDUTh5vQf1bbQZuS1a6Dun5GCu34Rzi5haPPcDy93a4IP+R2BFfEJUv3AAAAAElFTkSuQmCC",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAADspQD/fwD2qADrowD//wDjnQDrpADnoQDqowDUmgDoogDpowD9sQB/fwDumwD/vwD/wQD3sAC/fwCqqgC/vwDjnADenQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABphdpAAAAQHRSTlMA+gILKgEn1YxDDrdu/wIMBP+JBQMEQTcAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAsmBXHwAAAO5JREFUeNqNUtlyAyEME9jmWvZINm3//09rCAQ2nelET2BjS1gGPoGkEEjeg4cFLNgYwqan4/LAPlM7RA8vbOC7A7UqIbg7l2JFQrh5h4fsy7KLwPlb0GDtJc6vhonqhdis3ontPM6sEeCcGYircYOPkCLcYhTaOSZQF2dLOZsGLhQy5H8dvqd8oleY6Cm8I5ZITQe9LcgjlVFYw/8pMDFdG+7MPPENGTRkWFX/Jl4xf/mn1vnv+ct9UGfMOZ6XQfXxVh/knMfbTJFNTSF5zKY0KwVUNNjZysYn2GtqXoC2Nlur+rM25QGFkOSjvfwFLvwHkORFWSYAAAAASUVORK5CYII="),
    "all": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAAAzefM/f78AAP8ta9UA//8vcOFVVf8Af/8ubt0ubtwvceMAf38ub90ubdwvcNsqdtsubt0saeYwcuMubt4xcOEvcN8vb90vcN8xd+w4hP8ucOAzmf8ubOAAVVUAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACNxliHAAAAQHRSTlMA/gQBFAHSAwKtK68Cy/kpFFkNWZ0UpGP/Yv+YBSEDAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAqvzaxQAAAKNJREFUeNpVkFkSxCAIRAHXuESzz37/Yw6RykxC+SEPulEAOBSRJ1Lwj+NuzmSKMU6fHzNqjIg3RFshCfLU4RqWsmLWvnkQDNi12owDZw11GNTL6FS45JoOcr8ow0PGPsuAvaskrbR/H10Xr0QysWacwxKeiEXs+S3VIvb7sVqUbElTtHEL+cwktN2Zl1+SM85RY8GcFsIabR8bwJXV+3hFsokv52QFpSLz97YAAAAASUVORK5CYII=",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAAAxdeoAf/8ubt0AAP8vbt1VVf8/f79VVaoubt0A//8ubt0tbdoubtw/f/8ucOEwcuQvae8ubt0AVaovcOEvceMvceIvZ9Ivb+EAf38ydd0vceIucdwvcN0vX88vcN8ubuBVqv8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACk8y/sAAAAQHRSTlMA/QL1AZUDBANRAcwrdQQnVQ6zA3CxlgmbAhfJKFsQkUwDAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAYTPAywAAAPtJREFUeNqFkumWgyAMhS9hU6Dibm072/u/5ER0LGM9p/zQmI9s1wBvj7KWOmtOyO6jI+nwWY9DO9ZAcYwpxXruAeY/ubBXei/5VeY5DT7Y1Tegx8hGcDtT6sa3w/rB4e2znF0KXTApbq9BK2TEvCMtZEMu2XO5VLP7JK3wUJsdJWeocuQ2pEKOqiXhjVJbE1LCn3xejcYQTVBeyAnur8XZeh5rbWlcmrWZgJEnHb7Do74LKb5QuIwlCaVMT05eqEyqMKzyan1kHRDrvq8b4HpktElqi8SucE8GslVlHFSBlJNIvS7JxnCyJ4mxqmcrxL9SD/F1gd4eYzjmF6S0CMlIwsCSAAAAAElFTkSuQmCC"),
    "unread": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAAArbN0yduxVVf8xcN4ucNzz9v0ubt4tbd0A//8ucN6FqussbNy3zfMfY9tTiOMAAP8wcuU+fesvcN1Ce+CXt+0haucvatXl7fsub980b94xbuM/f7+90fVVqv/B1PUAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACPDM9/AAAAQHRSTlMA/P0D/UT+qogBfP90////AalBiP35/xX/UicuBP8D/wAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAbPBp0QAAAI1JREFUeNptkNkSwjAIRQlSbGzSprWba///L4WoTHVyXjKcXMgEgBL+sMNn8xcASLAMlTEsItIVZzRmvCWAgNPoyAnkxglrUMXctSS0HXNWJ6TIjaYajoTnrLTYiB568Uk5aVmZV2k3pdNjJD1MfV8UpbNqVVJn+05d8IdK/xT6o9EH74u7ged+Ofdi5AUYFwXGyL9OcwAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAAAsbd0xdOcxcN76+/4AVaoubt0vbdw/f/8ubtw/f7+Ute1olucwcN3G1/YA//9FfuExcuQwdOcAf/8nbORVVf8Af38eY9sAAP+90fQtbtxVqv9IgOLl7fsuaNy6z/QrcttVVaovceEvb94vceIAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABDAj9wAAAAQHRSTlMA/v7+/wPVNQSVBP7/1P8B/Y4wAv4DAv8B/UsD//8W/x0DvazGAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAi11R6gAAANRJREFUeNq1ktkSgjAMRbMJiEDZVHDf/v8bbQpUQJ6c8T50pjnNbZoU4A+qojiaKI5WHdktHXdBA2FRrCcqitCGYdscaEEH2MIdAuIcGb0Yc6bUqGVat5LsuYfM+0TaOo3BoY3IBrtEu+iuRwFhIpKRhhmpFUmQgh5Z90wDanaW7ITs0WAzrPzJcleo6VVzdTNCrmRrmtlnaDkT5EyHOmfIFz9CKfk++J7MssYiPALEsF5CT9teYy6P78a/bk3l5laW4URl2Q+0WZqyGT7Haqbq94/2BtssCn2/AC0tAAAAAElFTkSuQmCC"),
    "onem": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAADrpAD//wD2pwD/fwDnogDpowDtmwD/twD/AADpowD9sQDqowDnpACqqgC/fwDnoQDUfwB/fwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABWL5P1AAAAQHRSTlMA+gENAk6REwcBtf/CLAMEagYCAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAXD7g6gAAAI1JREFUeNqFkFkSgzAMQ+U1C0uA+x+WAKZNv6qZLH7jWKMAoYL/kmJW5BehzuBvzdxUiBZVHiicyD9FzrvIQl2LyJ4zcEilQVWOPjPN0wumOV0mjOIv8vLYqiKYX/dbSbcHbZrCUxEOFdHEyDTRZn3LkUBg5P1FcjI8OVeYAa3hOtchZl/rEJDjW+SedALnGgMNN8hsJAAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAADqpAD2pwD/fwDpowD//wDspADoogDooQDqogC/fwD/vwDkngCqqgDmmQD8sAD/AADMmQDnoQDknwB/fwCqVQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADiB9oVAAAAQHRSTlMA/AkC0AG1cCxVBAQyAw//AQWXQwIDAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAbf9v6gAAAMhJREFUeNqlUskWhCAMSwst4O4s//+rU+GN4DKnyQGxsSQNAn+jX38Q3ZICulvKwXtbbjAiEkXw3Xl4ED2u1CKjYzKwY1lqnYtA2KhQZJtenjj6jfLRtruvqOpz+QvvVePm1a2BLghrFhEMZ2awYskHw/HAwUr7SJNWRqc2rhHY+3x+3SHCtYtFGoqRKpUOYfVoBgjVRJ5bs7OciLY3I2CaKbxzkDMxpJF6zhYNxNlHOj8bMXORUIaxJaXTpblXeb4uvwDfbn/hA9VnBJvuWt8UAAAAAElFTkSuQmCC"),
    "groups": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAAB7Wvl5Wvd/f/+EYv+AXv97Wvl5Wfd7Wvn/AP91WPOqVf96WfdVVf9/P7+BXv+Vaf+BYP////9VVaoAAP+AXfx/AP9fX99mZv8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABZtw3AAAAAQHRSTlMA+jQC/v7NkrwBFgNCAwQ5BjoBAwG3AggFAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAzq3OAAAAAJ9JREFUeNptkFkOgzAQQz1LMiRAge73P2kdoK2Q8I8nT7GVDAAbzewC9LTRcCqDdlTMFrTHQNCjc0nJVT0l8Uxk6JKI+KDNJKP8kK4obSjvt/yLLgiWuGiV5sHyO0xVFwV04jATUJymCtSFQ+G5BWULtsoW/NeT1pDDI4ThOL5LXjsa1w815BGRM564YchU1Hc0HwjO12PlWnqukGZc4QdemwVYkkH9JwAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAAB6Wvl6Wvh/f/8AAP96Wvl3WPmAXv6GY/91Yv95WfhVVf+qVf+OY///AP96Wvh4Wff///9/f39/AP9/P/8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAxF0DLAAAAQHRSTlMA+M0CAbYT/v8NKgMDCgGWRAECAgQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAtLJDCQAAAMRJREFUeNqtUlsOwyAMMyTQ8ui79z/rCERbW63rzywhWZgkJgnwE5xJkAlYlY54ALOfXEUE+8YmzxK3Y+pN13WmtxlOqUMuEsF2piGQEmPBVXL/lt61/EWqtgS98WyVOiSJ4mjbyxmYlUYm/fYQQhh2YanSQ0dopUWfLXoEG0dnSh4rCTW3awk/NuyAi42DeZRTEL98WaRy5W+klNKNNJyiTrXioVaWUTaHdHE4lqlbQVkARKWet6fFGRMLqDSAqNL0sGwvMJcHTjWXl78AAAAASUVORK5CYII="),
    "docs": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAAArbN0ydesxdOEwcN0A//+xyfIAf38OWNgdYtpvm+cpbOC80fQvceMubt33+f0ucN7A0/V5oulShuMyd9wwZ9gAf/8vceIubt0ubt0ubtwAVaoAAP8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABQUgGoAAAAQHRSTlMA+P4U9wH/Av7+/v7/doj+ff/+/hQOAoi7fcYDAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAo4d5IQAAAIdJREFUeNptkNEOwiAMRVuobMCqbg7m1P//Tkslg8QdeDrcm7QAnPCBxLzfhZ3ZwkVUzk9z8LIDiF3RYCXiCoMoi/ER5CDJm63K3AqSaiouzrkFibrUWPC+pUhTQkA6VJinWW5TaPz4q3bFcFKclL6IXulHpUpUBfndr53ElL15uyobJ/2cP770DwddTGeTzAAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAAArbN0xdOktbt4xcN76+/5VVf8ubt1UiOMAf/+Rs+3b5vk/f78fZNsvceIAAP8Af3/o7/svbdpFf+Jvm+hVqv8vcN0/f/8vceIvbtpVVaqJreywyPIA//8AVf8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAC22i4HAAAAQHRSTlMA/f6x/v8D1v8C//8E/9ABAv9Q//8DUwSzZgP//wEDAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA/TeRtgAAALlJREFUeNp9klkSgyAQBQdEgsZAQOOS7f7HDLsyWOniQ+niMZYPwME7yCjo+P72AYRKD3cwq7xkpDR2y/MEQxEGQuYADSUFtImKHxRLqotqtUp4gjsoe6pvPcGV6h3UdKLoq7dMhNSBaQzm1qkKvlTjNTMSrLR2c2hdKXdNoAok5BapJmR9Bk8o2ozAd4kM+fNdWDG2j5jV6a/8xlMzLsAMj1SbTRa12VJtfLcWPkT4ciibzVRFDUPaDxEJCh5AejUcAAAAAElFTkSuQmCC"),
    "files": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAABteI5+fn9lcIVkcYZoc4hlboRlb4Rocoj///9odIdlb4RnboRmcIZncYZkbYRlb4RmboIAAP9ra4ZVqqpVcXFVVapVVX9VVVViYnUAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADvvG26AAAAQHRSTlMA/QJVKNWN57EBFNgslHJDsm4BEwMJAwYDDQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAX6LNRgAAAItJREFUeNplkNsSwyAIRBcVglpN0nv//0drO/GShBfgzC4zC9DKAONiVWf4Tp4QikQW90o8AilezN1qEHgGZBovOVpDSNOsbrv3QzZKmixdNu8fsUhBboeSHFUxnYxRzirVI8pE2XFFHjcSWIuVQg3wxlICFu3SIhljmDgSB99SXvHIqvlTBvRnDO0LntgEObJ6YoMAAAAASUVORK5CYII=",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAABsdoxmcIV9fn9lb4RlbYR1gJj///9jbIdacotoc4tmcIZkboRlcIVkboRncohpbHtmcYVlcYVXe3sAAP9caX9mb4RVVapmb4MA//9pcH9lb4R3gplVqqphaX99iqMAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAC4OT+5AAAAQHRSTlMA+q4D6yf+ARMKEs5SUGQxEpFoBwEWywOJASK1WgMi/wAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAARy/x7gAAANJJREFUeNq90tmOwyAMBVBflpbYcSBr21n//y/HjEaqKO3r+AEiH5CsXIj+yntbLhv1dSbizE+APL05AHOpZ1q5MX7rWH13aYbkNAITdXZArXmFo/Jgg3MxsVdIN8YARNsWuH2ZhpYCcvyIChcBbsY0iu57GU9GIfV0Gl/T9I+k+pLq8F8Ie0tAnhACZhbxDVkmkS0x4STv7d84HxbHmnWlEWHt8kr1KwmuTWS3jQNEuagAZfPttWzxh/oG9DFnT/tcwcXuBdRGyTlRL9b6rOvlLj/hVgkB1t5vFQAAAABJRU5ErkJggg=="),
    "bekleyen": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAADWK0P/AADvMUzjLkf/AH/aLUXVKUfXLEN/AAC/Pz+qAFXYLET/VVXSK0PXLET/Pz/MMzPYLUXgKEfgLkb/M2bGKj/hMUQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAfM61+AAAAQHRSTlMASgH99wLzDm0CBAPTAyuwBAWeGcYFJBoAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAstJWvgAAAIhJREFUeNplkOkShCAMg8PVcoru+f5vulDZETW/Oh9DkhYQOY2L3BUg4cNnskGZB+JEVihrVOQSDp9OZNRlZDVSVde3QXlBNmRNF718S9r/2eq7KhmP8meLmCzUhjQSrdo4vqXMOvcKgamijPYLSxJThp531IhER9+9kMs5nW+i8WTcznRXaFY/cf8DvmsJLBEAAAAASUVORK5CYII=",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAADbLUXpMEr/AAD/AH/aLUXhLkfWK0O/Pz/ZLEXZLETVKkvZLETZLEX/Pz//VVXGHDh/AADqMErMM0jwKEmqVVXnL0iqAFX/f39/AH//AFXmMEhVAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABuMVwNAAAAQHRSTlMA9/4BArX9MQRm0RCRTgQDCQLZDAwDjAMCAgMVAwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAUKZVzgAAAMpJREFUeNqlkscSwzAIRBFIWN2x08v/f2eQi8aZkZND9qg3CwsI4C9poF2ypwzdGEPLZ6FTyKHhLURxHNqEMULI1vYfRakQdjWQrWZNQpRPblJ6ytOwmsijUgpnsTKuW0fUYApaxAUn6GfX/SjMd7NS9FI+LD6CgzBTYzlGk/VaUhiaINmufb5BZHQyUWXMPhBNsYKSIS1sfLXDw6NZgkzseEm1d0F6s5LNfQz67QPlvq5U0AnaF5K+bXSGNLYONOv15QsNu4x+fL83S3MGORhP+OQAAAAASUVORK5CYII="),
    "gelmeyen": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAADtWgzqWQvzWAnrWQz/fwD/AAC/PwDnWQv8ZQ3cXQDnWAt/AAD1ZAnoWQx/fwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAe+VohAAAAQHRSTlMA+zQLbgIBBKr/B9oCCZ8CAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAANTaNCQAAAHFJREFUeNptUEkSwDAIolHTLF3+/9tq08nShBsOKAgs4EGugpQCO0LcPsSgFDjgOJRJYKe0gMqI6jZJYHMxktQL9ys7xberu8n4XV1lcuacepGuo5xJ+sls9CqyDM35hdj6EP+oVugaC1ntONZePGfCA8c+AqqP8rXlAAAAAElFTkSuQmCC",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAADsWgz4VQP/AADnWAr/fwDrWQvnWQzoWAv8YA3/PwDlWAuqVQB/fwC/PwD/Yw7fXw///wAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACihTvcAAAAQHRSTlMA/AgBUgNrMcz/BLIDAgQSEAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAE4QuZAAAAKJJREFUeNqVktsSgyAMRNdNIlhR2///2YJChfEy9ryRnYUsCZCgvSqMeIBAe63oNZZWAtwwDN2PeHCxmJiEvmvwlKlcGZZd9Vzm+jFAi6S5ULQPJdu8cZKmSxab4pAqYFxNsEM4wiXJ4eQrmGzjmQKTaHNi/0nXFwa5bINb8ye23Psxskg2pcwUefa9M6uhvPeh3IzyZgHWtWlQyJN1ozVsyb5hmwUxM+AE7AAAAABJRU5ErkJggg=="),
    "ertelenen": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEV5WfgAAABVVf97WviEY/17WvmAXv+qVf94WfZ/f/94WvFwTvjq5v7+/v95Wvjd1f0AAP+hivl5WPfKvfx6Yv+smPtVVaqIXP+3pvvTyP3k3v7/AP8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABdwHctAAAAQHRSTlP8AAMu/q/+A4oCDv///0P/Af58/w//Aw////8BAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAc6j5SwAAAJ9JREFUeNpF0FcWxCAIBVAeWFImvU3Z/z4HMJ74YblHFCDY4GxzZj+QC3CJ7L4p1EIi6YiiW6eMlYJRoAY8KzFWg2UxVAMxxG7035ctScCUET1qKhSV0BE9RNTpW1Kp91Ue2oZPqHQH0nsYjhJYn6c+bAeFiLMm4ag/jsiWahMqllQxq6XkSaW7ICt7LGWP+NXmnMAucsEbUQjsjWpLC//NjwRmXErNBgAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEV5WfgAAAB/f/+CYvz7+v56WvmAXv5VVf97Wvl5WvZ4WPeQdvmqVf//AP9/P/96Wvinkvp/P7////9vTPjZ0P0AAP/p5P5/T++EXv/Etvx/AP/h2v11Yv9/f38AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACbNRoJAAAAQHRSTlP9AAL+/0z+A7EWL/8DAQTO/wQB//8B/xAb/wL/DQIAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAW6NZWgAAAPpJREFUeNptktd2AyEMREcCRNnqtZ2e///N0BawHb2AdM8gEANqsdj5Ypee49xY+7g2tDCRD8YET8THiCIwDhABnMnpiZi8g0IOEefJnogpbBWkUAhZF9EX+01ycd+LED71jsiSKxql9VQ2jjKaKQgeEZSJ5YSqaECSZLjTT+vfEOBpQbzef8iQxYWMDOjamq1P6G0fkO0HYtda36Z64IyF3odBfOraz9OB/uIU1+n2HTPZ0uXju1qzro6t0qB4lBWycZkh/3o86cKd26dg0En/lDR776QKRbnQv7IZQKliADva5ogm8ybGB53WGMxWCzy/+DAV13Xmnv8Bw/cHv5YV/uYAAAAASUVORK5CYII="),
    "actions": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUWpksAAAAVo0oVo0kA/wAA/3/6/fsAqlUFnD11yJQAfwArq1oKnUBJt3IVnkgVoUkAvz/P7NkAf38VoUiI0KPX7+CFz6CEzp8YsFAAfz/Y8OEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADVWqh2AAAAQHRSTlP9ALbHAQL/A/7+Av39/jc2BP8CQP//////BP8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA/INxhwAAAJNJREFUeNpt0FsOhCAMBdBewAICijrv/S90ioCaydy/nhTSlgAMeR32rG8rJQEjLhkLGUzqyCRGFjNdMsNShnr1OhIpoQH6aEmBNIyQauA8+5Nclc/ZFW6BYmIO8aDEdwrMSZo7Rc/Lwr48P/96cJVGev/7GalTrkM4Vycpo/4stAnJnpPSLWora/87DmCtabHlhF9b9QToHolEygAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUWpUoAAAAAf38Vo0r7/fwA/wAWokkKnkEAqlUFnD0A/38VpEoXoUhLuHO14cUWoUmm3LrE6NFtxY0VokgpqlkAfz80r2E2sGPY8OGDzp+Gz6GJ0aSv38EAvz8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADCjPrYAAAAQHRSTlP+AAK6/wHL/gP+ApVH//85////cv8E/////////wQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAImtOFgAAALxJREFUeNp90lsSgyAMBdAEsAFRfPfd/W+zAccWEL0ffHBEMiSAh4Gw1ouIsug/ifyA2EhgZ2UU2wVjqnGCLBNvMmnsYJeGtwE/aPckAwmUyS4RLxes9kQPN5fJjEq9TIm8qGt6KtwApmW5UUq98z6ztCYpg/jrAQjuSo1e0lPeBqWeQdK72Dj9KmmF5FjcVmlW/Jt/eUDQzhktv+el/HlPmlJqpV1b6QegkZcostkG4GxsELWuouho2Mr5AvUIB1AN9lsgAAAAAElFTkSuQmCC"),
    "notlu": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEXpogEAAADllwDtpAD//wD34q/23aN/fwDqpADvwFXmngD12Zf/fwDnoQDmoQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADBNQd+AAAAQHRSTlP7AP4UAf//Aij+Lv8Ce4gAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAWtblAAAAAGNJREFUeNqdkNEKwCAIRb2zLau1///cpUlI7GmHAjtwoSsBuLHQkXRgcRimEjot+nhSAlOAkaY6HFV5qnK1a5wS1WlE9Rk0/gWb/ysEN+WpqGKhvNV+tLauQ6QaUuH7CivM475bEwOHQMTouQAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAADspAHmnQDnoQD//wDpowD++/X9qQDssSr/vwC/fwD77tL/AAD11Yvzznj/swDrpADnogDmmgDvpwDooADwwlrfnwDz0H5/fwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADRz7fCAAAAQHRSTlMA/f6xAVP/BP8EBP8B////yIoRO3r/CP8CAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAi8J9wgAAAJtJREFUeNqVkkkWwyAMQ7HjlKEpmTrd/6SlAVxwYZG/4iH0LEBKHWhXoCfFFMsIFco+FuxTPky0DVCxbBR9Vt3nWprXsHlEUMIEMKRpUULmTzKMkNBcGIPC5W8Jf2ZWNyHClQGUUk4hpQLsxGi+hv/yasVIV35gw8WPBGdmNa9s1dr7ylCARRRA0zvXxo0Vz1/HqFu24NO2wEXlA5hcCFI+H3WHAAAAAElFTkSuQmCC"),
    "cikarilan": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAABsdox+fn5VVapVVVVncYZlboRncYZmcYdncodocohmaoppaXBkboNmb4RkboRkbYJkbYM/f390gJhea3xlcYVVf38A//9ic4NVVX////9mb4Q/Pz9ga39VqqoAAP8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACAKZbzAAAAQHRSTlMA+gIDA60lajiV1A4LybaRS3ME/xVNBgEfBgH+BDIDAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAtNpSyAAAAKBJREFUeNptkFcSwzAIRBfULPcap+f+twzGkmc8CT9oHmhZAMD4DbOCNTKYC2BMtYQqihV8iDF4fBJriDrSCLuugaMHkbv6pZw6ZYwodSeCuDha8AZqDAr4fsNM7dbG8Btg1WiIseoAtppGdlTvajZblq7qWIDZmBov0TKnxXxJHumLRYh9L36HTMCmncRc2R9kc1mEUDz/3MmebyYz0/MLFWMEXKlNWf0AAAAASUVORK5CYII=",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAABqdIp+fn9VVapncodncYZmcYZmcYZmdIxkboZlb4UAAP8/f39VVVVncYdlboRncYdoao9lboRlboNVqqr///9lboRkboNdbn8A//9da4ZfX39mbn8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACdVT6GAAAAQHRSTlMA+wMDLLJM0xIx9gEEA21xiw6xUwMBxZYPARMIHgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA5iFJVAAAAOtJREFUeNqNkuuSgyAMhZPDXa1obe1t3/85N7CgMuN09vyCfElIzkD0Vf0XpkoK8GrB+0l3EN2QLhh2ANLOEqWI19rnSNGdnsxGkxoNi8z4qf1TlpPQY+UiFzYGunKXY+OyjCltoUtFj4Q6dvmRUZjuUVDMVcZ6iMgyX8soQ7qwCbQ3Yf3XUgmaBFxKE3jmWDfwWhIO26zScVtgB3LuDZttbxx9A5lj1UEvzB1PbfZWFNOEbRUGQOwPzCvOivKSoTqVdaNobNA22R8bAvqpzou7qv0efnLZ/mk+GXzW1uqZTkgZajgdDkqB/qVfc2IGSikv4ckAAAAASUVORK5CYII="),
    "aihist": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAADGFXa9AH7DFXXCFHW5FnTKF3fCFHTEFHjPAHDAFHP/AP/DFXR/AH/bGIO/FHOqAFX/AAD/AKq+FHO/FXP/AH+9E3OqAKoAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACKXuIgAAAAQHRSTlMA+QVTkAsRySkFbAGrAv6mAwEDJWECQgMAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA88WbmgAAAI5JREFUeNp9UMkWxCAIg4BLrdYus/z/n45dbG0Pk0Oe5EGIELWwhu7oIILuLKeNszYdL5ARZVYxRwucLVJkjoc0kufP+oh1sMccBp0BhN1+7As5doWTtTXN6luMzzo4rnDBrCPworvoVPwV1BfFXyH7L0B5iARsm3YgyRAS2v+mMrnQ+3GE/DwL0TLRH/wAZZcDhnLqb80AAAAASUVORK5CYII=",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAADEFXa9AH7DFHTDFXR/AH/DFHT/AADCFHTEFXX/AP+qAFW+FXP/AH/EFXPDFXX/AKrMAGa/FHO9GXe/FHW/FXOZAGbMAJkAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACkHgSoAAAAQHRSTlMA+wTTqAJQAZMpAQMlAhZqAwVmElniBQUAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA9ZRBQAAAOBJREFUeNqlUkeSBCEMk01OHSb+/6djYKrTsqfRhSrLyEIG+AtnMEZEtkiX5n6wmbXj0R1+QZM0lL1mEKZ+MRDZUzvDW7DLXlGFtq/DpKfHirutnNJzTrteJiXuKhTls96NaIJxiZ1/YuW4UYv4okc1veDhsZl3ZS0ss6XEJmIK6HkYXuphhVJT046HQe8w62ZZaRv2cpJyf8oXytv715o9M5XLbtMMGy1Xpl2xNKPvaoNC93XwYVgSqsGJ+RSvy2hPns1oTy2ogDKgiqxJ/fcnDB2iuyjqG5YhlSAZRfyMDyqjBe6MNE8qAAAAAElFTkSuQmCC"),
    "tags": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAAANlIUAf38MkIEPlIUNlYUAmWYOjX8AVVX3+/sA//95w7tNr6MGlo8hm44AqlUPopEGjn8A/38MkYPA498Mj4IAv38A/wAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAB3fYidAAAAQHRSTlMA/QJRvcgFEQP/Afz8DP8D//wCjv9QBAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAqZDxSwAAAHJJREFUeNpl0FkOgDAIBNCBWrV13+9/Uy1Sgzpf5EGbAACWzAP+4VxELIVkw/70/EgShzJTQdS0k7FETQi9mUvUhtW+TTT1RNlYvicTx4wBzsjoOxkz5rsj4mW+0h3KbJfUuoGaEbWXiH3kvgz/rhW1OgE/ZQLr5+RlwgAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAAAOlIUAfn4MkIENk4QAmWYDjX32+/oMkH8A//8MkoNJraIOk4MAv38vopQHj4CLy8QQo5JBqp4Mk4ROsKWAxr664Nwgm40OjX8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADtlKHfAAAAQHRSTlMA/QJSvAX9/zwBO//GBP/8////jP////8SAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAANvKNxAAAAJhJREFUeNp90usagyAIBmDAQq1VO2/3f6UrzRSZff/s9TEFAE5DOWe7xMrDo0sxMMmNlxumGOgFdes35kVbIH6+Zla2EY/WWn1moOtKI9e20TJb+9Z3if/63BGVxRsiozDa34UqJtSMwGjCr/cNG/ZqTsrcUee+Mld0QJoTvSnNVV3LVks2Lcn+SbQBqDEzBNScp/a0+XLxA0mAA+uBKdxAAAAAAElFTkSuQmCC"),
    "saved": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAAAubt0wc+YAAP8ubt0qf9Qtbdsubt0tbuIqZ9Q/f78AVf8Af/8tceI/f/8tcN0uct1VVf9VVaovceIucOAubdoAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACoRS/KAAAAQHRSTlMA+P4B2AYprCUIBAMCJARUJgMDhX1NAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA3CMwxQAAAFdJREFUeNrN0NkNgDAMA1DHKU1b7mv/VSmoIEAMgGXF0vsM8J0QBp/ThlaLqKMcoVTQ/xP5JprxSZyBhXQnQdhjGrFSUqFoHh1yvcVCSVHvm0+8HtbcZwOYegK3c0/JbQAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAAAubt0wcuUAf/8qadwA//8wcOE/f78tbtwAAP8sbdoxduwvcuMvcOBVVf8ubOcvcN9VVaovcN0wb+AubuAubuAvb98vcuIAf38AP38AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADh78pUAAAAQHRSTlMA/f0CFgElBEwBMQ3PjQMV/wNL/mNM1bUCBAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAcjqEeQAAAIBJREFUeNrtkssOwyAMBJfFKQRISN/N//9oUYkIKa0U9dw52RrZl13gxWhqsA+xV7ty8ugX0cFPrDlAFyWKquKvflcTvymq5bhRKQwX2KqzYpCU6Z3tFYcZ4xEYyHd1QZf2h4bdphxvDib3wcMFVxQQBaVhBiKbTumPY/5Z0efXT0McBUCvGJLRAAAAAElFTkSuQmCC"),
    "people": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEUAAAAOlocNk4QAf38A//8NkoMPpJMNlIUNlYYNlIUAqqoAqlUNln8A/wANmJMAVVUKin8NkYMAv38Xi4sAqn8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABGsIjRAAAAQHRSTlMA+60CAUr/cs6HAwMLAQoDGDkECwYAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADSk4SQAAAH5JREFUeNplkFkSwyAMQ2Uw2CRA0+X+Z61DoSX0fQlZo9EANIoHPOPK5i9PRk2qKeOX8+wiUXT+m9xwp0Yw2UOQjyUYsdt/ym5rl3lZVOU5LTuP9dVFY8chSqTpMNnbA9Ho3xene4UzTdTC1hhmS/DomwbR2VpGchMJ66+dvAH93wMRILG5KQAAAABJRU5ErkJggg==",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAAAOlIUAf38OkoQNlIUAqqoNk4QOlIQA//8JlY0Nk4QNkoQNk38Mi30AqlUMj4IAVVUAfz8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADm1IvEAAAAQHRSTlMA/QInzgOQbAEQs1MUJwMpAwQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAqaFoiQAAAKlJREFUeNp9kVkOxCAMQ50QAnSZ5f6XHURpoYSOf5B4UmI7QKcYMZfnDP2MZJBSeSxZFyJZLWMEKtKRveCoasV9n8dyosWMlBNRwhOSNLrQNtAP6LLh8DGxToOTYLuKqJvU4euXaTH/swuqwfFQI+MbqnsJnLvp97TEJHtjjDfddHmJvMkd0cZcq9WB5MsUnxEbGR0jryP2ChWpRUfH3K7YBajmkzNK+Ksff9UDmhGW+iYAAAAASUVORK5CYII="),
    "stores": ("iVBORw0KGgoAAAANSUhEUgAAABIAAAASCAMAAABhEH5lAAAA/1BMVEWhXAcAAAB/fwClWgedWgX/AACqYQagWwb/fwCgWwegWQWxaAn//wCoYAeZZgCfXAafXwCLRQChWwcAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACU4iVfAAAAQHRSTlP9AAIUKgH52gKuLA4B2QVTCAuOAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAdd4SRQAAAGJJREFUeNq1kEkSgCAMBLMgJuD+/8cKpMSoZ/sUuiZFZQARhwp24BrooTJz3l1qygqFuFqOayrFplRYRKgtBjDGynww3cqIAd8K0leFX1UsP9KiXuk21bPZYU24qno55CjPE7mpAk3xmp/EAAAAAElFTkSuQmCC",
        "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAMAAACelLz8AAAA/1BMVEUAAACgXAeqYQegWgZ/PwCgWwapVQD/fwC/PwChWwZ/fwD/AACnYAecWAWiWgefWwd/AACoYAegXAeeVwifWweRbQCgWwe/fwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABgB5XMAAAAQHRSTlMA/f5TBLUFAgSaAgGmKTBDApFhHfkH0AQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADwVK3QAAAHdJREFUeNrlkjsSgCAMBcPHKEHFv/e/qSCMgdFGW3fSwBKKvAB8BTVGXvQM4Noq0E5gC0PQCZlQetUnOwWlQUkRkYY7bKnEZhJjF1yurp+lQEul4jcKmr+q5VkRzDw6nmHvha8+RpnjfMIpmhvpskbCOsMf8fMOHkIPBX6FdgddAAAAAElFTkSuQmCC"),
}
