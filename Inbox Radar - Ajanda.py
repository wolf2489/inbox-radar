# Inbox Radar - Ajanda
#
# Arama penceresinin sagindaki paneller (soldaki agactan secilir):
#  - Aksiyonlar: aksiyon alinacak mailler. Sag tik -> "Aksiyon listesine ekle" ya da Outlook'ta bayrakli mailler.
#    Is bitince "Bitti" -> listeden kalkar. Sadece bu programin veritabaninda durur; Outlook'taki bayraklara DOKUNMAZ.
#  - Yaklasanlar: Outlook takviminden onumuzdeki gunler (sadece okunur) + son tarihli aksiyonlar.
#    "Ilgili mailler": toplantinin konusu ve katilimcilariyla ilgili son mailler (toplanti hazirligi).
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
    class ActionsPanel(ttk.Frame):
        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            ttk.Label(self, text=L("⚑ Aksiyonlar", "⚑ Actions"), font=("Segoe UI", 14, "bold")).pack(anchor="w")
            ttk.Label(self, text=L("Sağ tık → “Aksiyon listesine ekle” ile gelir. Bitince “Bitti” (ya da Delete). Outlook'ta hiçbir şey değişmez.",
                                   "Added via right-click → “Add to actions”. When finished: “Done” (or Delete). Nothing changes in Outlook."),
                      foreground="#666").pack(anchor="w", pady=(0, 6))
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

    # ======================================================== YAKLASANLAR
    class CalendarPanel(ttk.Frame):
        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            ttk.Label(self, text=L("📅 Yaklaşanlar", "📅 Upcoming"), font=("Segoe UI", 14, "bold")).pack(anchor="w")
            ttk.Label(self, text=L("Outlook takviminden (sadece okunur). Bir toplantı seçip “İlgili mailler” → toplantıya hazırlık.",
                                   "From the Outlook calendar (read only). Select a meeting → “Related mails” to prepare."),
                      foreground="#666").pack(anchor="w", pady=(0, 6))
            bar = ttk.Frame(self); bar.pack(fill="x", pady=(0, 6))
            ttk.Label(bar, text=L("Aralık:", "Range:")).pack(side="left")
            self.rng = {L("Bugün", "Today"): 1, L("3 gün", "3 days"): 3, L("7 gün", "7 days"): 7,
                        L("14 gün", "14 days"): 14, L("30 gün", "30 days"): 30}
            self.rng_v = tk.StringVar(value=L("7 gün", "7 days"))
            cb = ttk.Combobox(bar, textvariable=self.rng_v, values=list(self.rng), state="readonly", width=10)
            cb.pack(side="left", padx=6); cb.bind("<<ComboboxSelected>>", lambda e: self.load())
            ttk.Button(bar, text=L("Yenile", "Refresh"), command=self.load).pack(side="left")
            ttk.Button(bar, text=L("📧 İlgili mailler", "📧 Related mails"), command=self.related).pack(side="left", padx=6)
            ttk.Button(bar, text=L("Outlook'ta aç", "Open in Outlook"), command=self.open_event).pack(side="left")
            self.info = ttk.Label(bar, text="", foreground="#555"); self.info.pack(side="right")
            tf = ttk.Frame(self); tf.pack(fill="both", expand=True)
            cols = ("day", "time", "dur", "subject", "where", "who", "kind")
            heads = {"day": L("Gün", "Day"), "time": L("Saat", "Time"), "dur": L("Süre", "Length"),
                     "subject": L("Konu", "Subject"), "where": L("Yer", "Location"), "who": L("Düzenleyen", "Organizer"),
                     "kind": L("Tür", "Type")}
            self.t = tree(tf, cols, heads, {"day": 150, "time": 70, "dur": 80, "subject": 440, "where": 200, "who": 170, "kind": 90}, sortable=False)
            self.t.configure(selectmode="browse")
            self.t.tag_configure("today", font=("Segoe UI", 10, "bold"))
            self.t.tag_configure("action", foreground="#C55A11")
            self.t.tag_configure("day", background="#EEF3F8", font=("Segoe UI", 10, "bold"))
            self.t.bind("<Double-1>", lambda e: self.related())
            self.events = {}
            self.loaded = False

        def load(self):
            self.loaded = True
            days = self.rng.get(self.rng_v.get(), 7)
            start = dt.datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
            end = start + dt.timedelta(days=days)
            items, err = [], None
            self.config(cursor="watch"); self.info.config(text=L("Takvim okunuyor…", "Reading calendar…")); self.update()
            try:
                ns = outlook()
                q = (f"@SQL=\"urn:schemas:calendar:dtstart\" >= '{start:%Y-%m-%d %H:%M}' "
                     f"AND \"urn:schemas:calendar:dtstart\" < '{end:%Y-%m-%d %H:%M}'")
                for st in followed_stores(ns, self.db):
                    try:
                        cal = st.GetDefaultFolder(9)          # olFolderCalendar, sadece okunur
                    except Exception:
                        continue
                    its = cal.Items; its.IncludeRecurrences = True; its.Sort("[Start]")
                    r = its.Restrict(q); it = r.GetFirst(); n = 0
                    while it is not None and n < 500:
                        try:
                            s = it.Start; s = dt.datetime(s.year, s.month, s.day, s.hour, s.minute)
                            if start <= s < end:
                                people = ";".join(x for x in (it.RequiredAttendees or "", it.OptionalAttendees or "") if x)
                                items.append((s, it.Duration, it.Subject or "", it.Location or "", it.Organizer or "",
                                              it.AllDayEvent, st.StoreID, it.EntryID, it.MeetingStatus, people))
                        except Exception:
                            pass
                        n += 1; it = r.GetNext()
            except Exception as e:
                err = str(e)[:80]
            finally:
                self.config(cursor="")
            acts = self.db.execute("select a.due, m.subject, m.sender, a.k from actions a left join mails m on m.k=a.k "
                                   "where a.done=0 and a.due<>'' and a.due < ?", (end.strftime("%Y-%m-%d"),)).fetchall()
            self.t.delete(*self.t.get_children()); self.events = {}
            rows = [(x[0], "ev", x) for x in items]
            for a in acts:
                d = dt.datetime.strptime(a[0], "%Y-%m-%d")
                rows.append((max(d, start), "act", a))
            rows.sort(key=lambda r: (r[0].date(), 0 if r[1] == "act" else 1, r[0]))
            today = dt.date.today(); last = None
            names = [L("Pzt", "Mon"), L("Sal", "Tue"), L("Çar", "Wed"), L("Per", "Thu"), L("Cum", "Fri"), L("Cmt", "Sat"), L("Paz", "Sun")]
            for i, (s, kind, x) in enumerate(rows):
                if s.date() != last:
                    last = s.date()
                    lab = L("BUGÜN ", "TODAY ") if last == today else L("YARIN ", "TOMORROW ") if last == today + dt.timedelta(days=1) else ""
                    self.t.insert("", "end", iid=f"d{i}", tags=("day",), values=(f"{lab}{names[last.weekday()]} {last:%d.%m.%Y}", "", "", "", "", "", ""))
                if kind == "ev":
                    _, dur, subj, loc, org, allday, sid, eid, ms, people = x
                    tm = L("tüm gün", "all day") if allday else f"{s:%H:%M}"
                    d = "" if allday else (f"{dur // 60} sa {dur % 60:02d} dk" if dur >= 60 else f"{dur} dk")
                    typ = L("iptal", "cancelled") if ms in (5, 7) else L("toplantı", "meeting") if ms in (1, 3) else L("randevu", "appointment")
                    iid = f"e{i}"; self.events[iid] = ("ev", eid, sid, subj, people, org)
                    self.t.insert("", "end", iid=iid, tags=("today",) if s.date() == today else (), values=("", tm, d, subj, loc, org, typ))
                else:
                    due, subj, snd, k = x
                    late = L(" (gecikmiş!)", " (overdue!)") if due < today.isoformat() else ""
                    iid = f"a{i}"; self.events[iid] = ("act", k)
                    self.t.insert("", "end", iid=iid, tags=("action",),
                                  values=("", "", "", L("⚑ Aksiyon son günü: ", "⚑ Action due: ") + (subj or "") + late,
                                          "", name_of(snd), L("aksiyon", "action")))
            self.info.config(text=(L("Outlook açık değil, takvim okunamadı", "Outlook is not running, calendar not read") if err
                                   else L(f"{len(items)} takvim kaydı", f"{len(items)} calendar items")) +
                             (L(f" · {len(acts)} son tarihli aksiyon", f" · {len(acts)} actions due") if acts else ""))

        def current(self):
            sel = self.t.selection()
            return self.events.get(sel[0]) if sel else None

        def related(self):
            ev = self.current()
            if not ev:
                self.info.config(text=L("Önce bir toplantı seç", "Select a meeting first")); return
            if ev[0] == "act":
                app.reveal_mail(ev[1]); return
            _, eid, sid, subj, people, org = ev
            names = [p.strip() for p in (people + ";" + org).split(";") if p.strip()]
            app.show_meeting(subj, names)

        def open_event(self):
            ev = self.current()
            if ev and ev[0] == "ev":
                try:
                    outlook().GetItemFromID(ev[1], ev[2]).Display()
                except Exception:
                    pass

    # ======================================================== KISILER
    class PeoplePanel(ttk.Frame):
        def __init__(self, master):
            super().__init__(master, padding=(10, 10, 10, 6))
            self.db = app.db
            ttk.Label(self, text=L("👤 Kişiler", "👤 People"), font=("Segoe UI", 14, "bold")).pack(anchor="w")
            ttk.Label(self, text=L("Bana mail atan kişiler (sistem/kurum adresleri hariç). Çift tık → o kişiden gelen mailler.",
                                   "People who mail me (system addresses excluded). Double-click → mails from that person."),
                      foreground="#666").pack(anchor="w", pady=(0, 6))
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
            tf = ttk.Frame(self); tf.pack(fill="both", expand=True)
            cols = ("name", "addr", "n", "star", "last", "mine", "acts")
            heads = {"name": L("Kişi", "Person"), "addr": L("Adres", "Address"), "n": L("Gelen", "Received"),
                     "star": L("★ bana özel", "★ personal"), "last": L("Son mail", "Last mail"),
                     "mine": L("Benim son mailim", "My last mail"), "acts": L("Açık aksiyon", "Open actions")}
            self.t = tree(tf, cols, heads, {"name": 220, "addr": 260, "n": 70, "star": 90, "last": 130, "mine": 130, "acts": 90})
            self.t.configure(selectmode="browse")
            self.t.bind("<Double-1>", lambda e: self.open_person() if self.t.identify_region(e.x, e.y) == "cell" else None)
            self.t.bind("<Return>", lambda e: self.open_person())
            self.all = []; self.loaded = False

        def load(self):
            self.loaded = True
            days = self.per.get(self.per_v.get(), 30)
            since = (dt.datetime.now() - dt.timedelta(days=days)).strftime("%Y-%m-%d")
            self.config(cursor="watch"); self.update()
            try:
                rows = self.db.execute(
                    "select sender, count(*), sum(onem like '%★%'), max(received) from mails "
                    "where ben=0 and received>=? group by sender order by max(received) desc limit 800", (since,)).fetchall()
                acts = dict(self.db.execute("select m.sender, count(*) from actions a join mails m on m.k=a.k where a.done=0 group by m.sender").fetchall())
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
            ttk.Label(self, text=L("🤖 AI geçmişi", "🤖 AI history"), font=("Segoe UI", 14, "bold")).pack(anchor="w")
            ttk.Label(self, text=L("AI'a gönderdiklerin ve cevapları. Cevap: AI uygulamasında cevabın “Kopyala” düğmesine bas, Inbox Radar yakalar "
                                   "(ya da sonradan “📥 Panodakini cevap yap”). Sen silene kadar durur.",
                                   "What you sent to AI and the answers. Answer: press “Copy” under the answer in the AI app, Inbox Radar catches it "
                                   "(or later “📥 Use clipboard as answer”). Kept until you delete it."),
                      foreground="#666", wraplength=1100, justify="left").pack(anchor="w", pady=(0, 6))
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
            ttk.Label(self, text=L("🗂 Gruplar", "🗂 Groups"), font=("Segoe UI", 14, "bold")).pack(anchor="w")
            ttk.Label(self, text=L("Grubu açmak için ▸ işaretine bas. Maile çift tık → o maile gider.",
                                   "Press ▸ to open a group. Double-click a mail → go to that mail."),
                      foreground="#666").pack(anchor="w", pady=(0, 6))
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

    return ActionsPanel, CalendarPanel, PeoplePanel, AIPanel, GroupsPanel
