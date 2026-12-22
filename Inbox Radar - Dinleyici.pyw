# Inbox Radar - Dinleyici
#
# Calisan Outlook'tan mailleri SADECE OKUR ve eksiz metinlerini tek bir
# veritabanina yazar: Cikti\Inbox Radar - Mailler.db
# Arama icin: "Inbox Radar - Arama Penceresi.pyw"
#
# - Outlook'ta hicbir seyi degistirmez: silmez, tasimaz, okundu yapmaz, kaydetmez.
# - Ekleri kopyalamaz; sadece ek adlarini kaydeder.
# - Yeni mail gelince (NewMailEx / ItemAdd) birkac saniyede ekler.
# - Ilk calismada eski mailleri bir kez cikarir, sonra sadece yenileri ekler.
# - Her 10 dakikada bir kacirilan mail var mi diye kontrol eder.
# - Outlook kapanirsa bekler, acilinca kaldigi yerden devam eder.
# - Sadece arama penceresinde "Takip et" isaretli posta kutularini okur (meta: stores_off = takip edilmeyenler).
#
# Kullanim:
#   pythonw "Inbox Radar - Dinleyici.pyw"          (arka planda, normal)
#   python  "Inbox Radar - Dinleyici.pyw" --test 20 (sadece 20 mail, test)

import os, sys, re, time, json, hashlib, datetime, logging, traceback, importlib.util

import pythoncom
import win32com.client
import win32event, win32api, winerror
import win32timezone      # Outlook tarihleri icin sart (pywin32 gizlice yukler; exe'de eksik kalmasin)

BASE = os.path.dirname(os.path.abspath(__file__))
_spec = importlib.util.spec_from_file_location("ortak", os.path.join(BASE, "Inbox Radar - Ortak.py"))
ortak = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(ortak)
os.makedirs(ortak.DATA, exist_ok=True)
LOG_PATH = os.path.join(ortak.DATA, "Inbox Radar - Kayit.log")

SWEEP_SECONDS = 600          # kacirilan mail kontrolu araligi
UNREAD_SECONDS = 3           # klasorlerin okunmamis sayacina bakma araligi (sadece degisen klasor okunur)
UNREAD_FULL_SECONDS = 120    # okunmamislarin tam kontrolu
BACKFILL_PAUSE_EVERY = 25    # her N mailde bir olaylari isle ve Outlook'a nefes aldir
BACKFILL_PAUSE_SEC = 0.05

MAIL_CLASSES = {43, 53, 54, 55, 56, 57}   # MailItem + toplanti istekleri/yanitlari
SKIP_FOLDER_NAMES = {
    "junk email", "gereksiz e-posta", "sync issues", "eşitleme sorunları",
    "conflicts", "çakışmalar", "local failures", "yerel hatalar",
    "server failures", "sunucu hataları", "rss feeds", "rss akışları",
    "outbox", "giden kutusu", "drafts", "taslaklar",
}
PR_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"

logging.basicConfig(filename=LOG_PATH, level=logging.INFO, encoding="utf-8",
                    format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("mail")
if sys.stdout and sys.executable.lower().endswith("python.exe"):
    log.addHandler(logging.StreamHandler(sys.stdout))


# ---------------------------------------------------------------- yardimcilar
def key_for(store_id, entry_id):
    return hashlib.sha1((store_id + "|" + entry_id).encode()).hexdigest()[:12]

def fmt_dt(d):
    try:
        return datetime.datetime(d.year, d.month, d.day, d.hour, d.minute)
    except Exception:
        return None

def safe(fn, default=""):
    try:
        v = fn()
        return default if v is None else v
    except Exception:
        return default


class State:
    def __init__(self):
        self.db = ortak.connect()
        self.keys = {r[0] for r in self.db.execute("select k from mails")}
        self.pending = 0

    def has(self, k):
        return k in self.keys

    def add(self, m):
        if ortak.insert_mail(self.db, m):
            self.keys.add(m["k"])
            self.pending += 1
            if self.pending >= 50:
                self.commit()
            return True
        self.keys.add(m["k"])
        return False

    def commit(self):
        self.db.commit(); self.pending = 0

    def get(self, k, default=None):
        r = self.db.execute("select v from meta where k=?", (k,)).fetchone()
        return r[0] if r else default

    def set(self, k, v):
        self.db.execute("insert or replace into meta values (?,?)", (k, v)); self.db.commit()


# ---------------------------------------------------------------- mail -> veritabani
def sender_text(it):
    name = safe(lambda: it.SenderName)
    addr = safe(lambda: it.PropertyAccessor.GetProperty(PR_SMTP))
    if not addr:
        a = safe(lambda: it.SenderEmailAddress)
        addr = a if "@" in a else ""
    if not addr and safe(lambda: it.SenderEmailType) == "EX":
        addr = safe(lambda: it.Sender.GetExchangeUser().PrimarySmtpAddress)
    return f"{name} <{addr}>" if addr else name

PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"

def recipients_smtp(it):
    """Kime ve CC alicilarinin e-posta adresleri: ('a@x; b@y', 'c@z'). Sadece okur."""
    to, cc = [], []
    for i in range(1, safe(lambda: it.Recipients.Count, 0) + 1):
        r = safe(lambda: it.Recipients.Item(i), None)
        if r is None:
            continue
        a = safe(lambda: r.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)) or safe(lambda: r.Address)
        if not a:
            continue
        t = safe(lambda: r.Type, 1)
        (to if t == 1 else cc if t == 2 else []).append(a)
    return "; ".join(to), "; ".join(cc)

PR_LONGTERM_ID = "http://schemas.microsoft.com/mapi/proptag/0x66700102"

def table_rows(folder, cols=(), flt=None):
    """Klasor tablosunu toplu okur: (kalici EntryID, *cols). Cevrimici klasorlerde tablonun EntryID'si gecicidir
    ve kayitlarla eslesmez; o yuzden kalici kimlik ayrica istenir."""
    t = folder.GetTable(flt) if flt else folder.GetTable()
    t.Columns.RemoveAll()
    for c in ("EntryID", PR_LONGTERM_ID) + tuple(cols):
        t.Columns.Add(c)
    while not t.EndOfTable:
        for r in t.GetArray(500):
            yield (bytes(r[1]).hex().upper() if r[1] else r[0],) + tuple(r[2:])

def mail_when(it):
    return fmt_dt(safe(lambda: it.ReceivedTime, None) or safe(lambda: it.SentOn, None)
                  or safe(lambda: it.CreationTime, None))

def write_mail(it, store_name, store_id, state):
    """Maili sadece okuyup veritabanina ekler. Outlook nesnesinde hicbir sey degistirmez."""
    if safe(lambda: it.Class, 0) not in MAIL_CLASSES:
        return False
    eid = safe(lambda: it.EntryID)
    if not eid:
        return False
    k = key_for(store_id, eid)
    if state.has(k):
        return False

    when = mail_when(it) or datetime.datetime(1900, 1, 1)
    subject = safe(lambda: it.Subject)
    folder = safe(lambda: it.Parent.FolderPath)
    atts = []
    for i in range(1, safe(lambda: it.Attachments.Count, 0) + 1):
        nm = safe(lambda: it.Attachments.Item(i).FileName)
        if nm:
            atts.append(nm)
    body = safe(lambda: it.Body).replace("\r\n", "\n")
    to_smtp, cc_smtp = recipients_smtp(it)

    return state.add({
        "to_smtp": to_smtp or "-", "cc_smtp": cc_smtp, "unread": 1 if safe(lambda: it.UnRead, False) else 0,
        "k": k, "entry_id": eid, "store_id": store_id, "store": store_name,
        "folder": folder, "received": f"{when:%Y-%m-%d %H:%M}",
        "sender": sender_text(it), "to_": safe(lambda: it.To), "cc": safe(lambda: it.CC),
        "subject": subject, "attachments": ", ".join(atts), "body": body,
    })


# ---------------------------------------------------------------- klasorler
def mail_folders(root):
    stack = [root]
    while stack:
        f = stack.pop()
        name = safe(lambda: f.Name).lower()
        if name in SKIP_FOLDER_NAMES:
            continue
        if safe(lambda: f.DefaultItemType, 0) == 0:   # olMailItem
            yield f
        for sub in com_list(safe(lambda: f.Folders, None)):
            stack.append(sub)

def com_list(coll):
    """COM koleksiyonunu indeksle okur (early/late binding farki olmadan)."""
    if coll is None:
        return []
    out = []
    for i in range(1, safe(lambda: coll.Count, 0) + 1):
        x = safe(lambda: coll.Item(i), None)
        if x is not None:
            out.append(x)
    return out

def stores(ns, skip=()):
    """Outlook'taki posta kutulari; skip: takip edilmeyenlerin adlari."""
    for st in com_list(safe(lambda: ns.Stores, None)):
        name = safe(lambda: st.DisplayName)
        if not name or name in skip:
            continue
        sid = safe(lambda: st.StoreID)
        root = safe(lambda: st.GetRootFolder(), None)
        if sid and root is not None:
            yield name, sid, root


class Restart(Exception):
    """Takip edilen posta kutulari degisti: yeniden baglan."""


def read_skip(state):
    try:
        return set(json.loads(state.get("stores_off", "[]") or "[]"))
    except Exception:
        return set()


# ---------------------------------------------------------------- olaylar
class AppEvents:
    ctx = None
    def OnNewMailEx(self, ids):
        AppEvents.ctx.queue.extend((ids or "").split(","))

class ItemsEvents:
    ctx = None
    def OnItemAdd(self, item):
        try:
            AppEvents.ctx.handle_item(item)
        except Exception:
            log.warning("ItemAdd hatasi: %s", traceback.format_exc(limit=1))


class Runner:
    def __init__(self, test_limit=0, once=False):
        self.test_limit = test_limit
        self.once = once
        self.state = State()
        self.queue = []
        self.hooks = []
        self.written = 0

    def connect(self):
        self.app = win32com.client.GetActiveObject("Outlook.Application")
        self.ns = self.app.GetNamespace("MAPI")
        self.skip = read_skip(self.state)
        self.store_map, all_names = {}, []
        try:
            sent = set(json.loads(self.state.get("sent_folders", "[]") or "[]"))
        except Exception:
            sent = set()
        for st in com_list(safe(lambda: self.ns.Stores, None)):
            name, sid = safe(lambda: st.DisplayName), safe(lambda: st.StoreID)
            if name:
                all_names.append(name)
            if name and sid and name not in self.skip:
                self.store_map[sid] = name
                p = safe(lambda: st.GetDefaultFolder(5).FolderPath)      # olFolderSentMail: adi her dilde farkli
                if p:
                    sent.add(p)
        self.state.set("sent_folders", json.dumps(sorted(sent), ensure_ascii=False))   # "ben kimim" buradan ogrenilir
        self.state.set("stores_all", json.dumps(all_names, ensure_ascii=False))   # pencere listede gostersin
        if not (self.once or self.test_limit):
            AppEvents.ctx = self; ItemsEvents.ctx = self
            self.app_ev = win32com.client.WithEvents(self.app, AppEvents)

    def status(self, text):
        self.state.set("status", f"{datetime.datetime.now():%H:%M} {text}")

    def hook_folders(self):
        self.hooks = []
        for name, sid, root in stores(self.ns, self.skip):
            for f in mail_folders(root):
                items = safe(lambda: f.Items, None)
                if items is not None:
                    self.hooks.append(win32com.client.WithEvents(items, ItemsEvents))
        log.info("%d klasor anlik izleniyor", len(self.hooks))

    def alive(self):
        """Outlook hala bagli mi? Degilse hata firlatir (safe ile yutulmaz)."""
        return self.ns.Stores.Count

    def store_of(self, item):
        sid = safe(lambda: item.Parent.StoreID)
        return self.store_map.get(sid, safe(lambda: item.Parent.Store.DisplayName, "Diger")), sid

    def handle_item(self, item):
        name, sid = self.store_of(item)
        if sid not in self.store_map:        # takip edilmeyen posta kutusu
            return
        if sid and write_mail(item, name, sid, self.state):
            self.written += 1
            self.state.commit()
            log.info("yeni: %s", safe(lambda: item.Subject)[:80])

    def drain(self):
        pythoncom.PumpWaitingMessages()
        while self.queue:
            eid = self.queue.pop().strip()
            if eid:
                it = safe(lambda: self.ns.GetItemFromID(eid), None)
                if it is not None:
                    try:
                        self.handle_item(it)
                    except Exception as e:
                        log.warning("yeni mail yazilamadi: %s", str(e)[:100])

    def scan(self, recent_only=False):
        """recent_only=False: tam tarama (ilk sefer).
        recent_only=True: her klasorde en yeniden basla, art arda KNOWN_STOP
        tane zaten kayitli mail gorunce o klasoru birak (hizli kontrol)."""
        KNOWN_STOP = 30
        n = 0
        for name, sid, root in stores(self.ns, self.skip):
            for f in mail_folders(root):
                items = safe(lambda: f.Items, None)
                if items is None:
                    continue
                safe(lambda: items.Sort("[ReceivedTime]", True))
                known_run = 0
                it = safe(lambda: items.GetFirst(), None)
                while it is not None:
                    try:
                        ok = write_mail(it, name, sid, self.state)
                    except Exception as e:
                        log.warning("mail atlandi (%s): %s", str(e)[:100], safe(lambda: it.Subject)[:60])
                        ok = False
                    if ok:
                        n += 1; self.written += 1; known_run = 0
                        if self.test_limit and self.written >= self.test_limit:
                            self.state.commit(); return n
                        if n % BACKFILL_PAUSE_EVERY == 0:
                            self.drain(); time.sleep(BACKFILL_PAUSE_SEC)
                        if n % 200 == 0:
                            self.status(f"guncelleniyor: {n} yeni mail ({name})")
                    else:
                        known_run += 1
                        if recent_only and known_run >= KNOWN_STOP:
                            break
                    it = safe(lambda: items.GetNext(), None)
                self.state.commit()
                self.drain()
                self.alive()   # Outlook kapandiysa burada hata verir, tarama "bitti" sayilmaz
        self.state.commit()
        self.alive()
        return n

    def catch_up(self):
        """Ilk seferse tam tarama, degilse sadece yeni mailler."""
        if self.state.get("full_done") != "1":
            log.info("ilk tam tarama basliyor")
            self.status("ilk tam tarama basladi")
            n = self.scan(recent_only=False)
            if self.test_limit:
                return n
            self.state.set("full_done", "1")
            log.info("ilk tam tarama bitti: %d mail", n)
        else:
            n = self.scan(recent_only=True)
            log.info("kontrol: %d yeni mail eklendi", n)
        self.state.set("last_update", f"{datetime.datetime.now():%Y-%m-%d %H:%M}")
        self.status(f"guncel ({n} yeni mail eklendi)")
        return n

    def backfill_recipients(self, first_ids=()):
        """Adresleri olmayan eski maillere alici e-posta adreslerini ekler (sadece okur).
        first_ids: once bunlar islenir (or. bir aramanin sonuclari)."""
        db = self.state.db
        todo = [i for i in first_ids]
        todo += [r[0] for r in db.execute(
            "select id from mails where coalesce(to_smtp,'')='' and coalesce(cc_smtp,'')='' order by received desc")]
        seen, n = set(), 0
        for mid in todo:
            if mid in seen:
                continue
            seen.add(mid)
            r = db.execute("select entry_id, store_id, to_smtp, cc_smtp from mails where id=?", (mid,)).fetchone()
            if not r or (r[2] or r[3]):
                continue
            it = safe(lambda: self.ns.GetItemFromID(r[0], r[1]), None)
            to_s, cc_s = recipients_smtp(it) if it is not None else ("", "")
            ortak.update_recipients(db, mid, to_s or "-", cc_s)
            n += 1
            if n % 200 == 0:
                db.commit(); pythoncom.PumpWaitingMessages()
                self.status(f"alici adresleri: {n}/{len(todo)}")
                log.info("alici adresleri: %d", n)
            if n % 1000 == 0:
                self.alive()
        db.commit()
        log.info("alici adresleri tamam: %d mail", n)
        return n

    # --- okunmamis durumu: Outlook -> Inbox Radar (tek yonlu, sadece okur)
    def unread_keys(self, folder, sid):
        return {key_for(sid, r[0]) for r in table_rows(folder, flt="[UnRead] = True")}

    def set_unread(self, on, off):
        db = self.state.db
        n = sum(db.execute("update mails set unread=1 where k=? and coalesce(unread,0)=0", (k,)).rowcount for k in on)
        n += sum(db.execute("update mails set unread=0 where k=? and unread=1", (k,)).rowcount for k in off)
        if n:        # pencere bu sayaca bakip kalin yazilari tazeler
            self.state.set("unread_rev", str(int(self.state.get("unread_rev", "0") or 0) + 1))
        db.commit()
        return n

    def unread_full(self):
        self.unread_f, now, failed = [], set(), set()
        for _, sid, root in stores(self.ns, self.skip):
            for f in mail_folders(root):
                try:
                    cnt = f.UnReadItemCount; ks = self.unread_keys(f, sid)
                except Exception as e:
                    failed.add(sid); log.warning("okunmamis bilgisi alinamadi: %s", str(e)[:100]); continue
                self.unread_f.append([f, sid, cnt, ks]); now |= ks
        have = {k for k, s in self.state.db.execute("select k, store_id from mails where unread=1")
                if s in self.store_map and s not in failed}
        self.next_unread_full = time.time() + UNREAD_FULL_SECONDS
        return self.set_unread(now, have - now)

    def unread_check(self):
        """Sayaci degisen klasorleri yeniden okur; arada bir tam kontrol yapar."""
        if time.time() >= getattr(self, "next_unread_full", 0):
            return self.unread_full()
        n = 0
        for x in self.unread_f:
            cnt = safe(lambda: x[0].UnReadItemCount, None)
            if cnt is None or cnt == x[2]:
                continue
            try:
                ks = self.unread_keys(x[0], x[1])
            except Exception:
                continue
            n += self.set_unread(ks - x[3], x[3] - ks); x[2], x[3] = cnt, ks
        return n

    def fix_dates(self):
        """1.0.4 ve oncesi exe'nin 1900 diye yazdigi tarihleri Outlook'tan yeniden okuyup duzeltir (sadece okur).
        Mailleri tek tek acmak cok yavas; klasorun tablosu (EntryID + tarih) toplu okunur."""
        if self.state.get("dates_fixed"):
            return 0
        db, n = self.state.db, 0
        todo = {(s, e): i for i, e, s in db.execute("select id, entry_id, store_id from mails where received < '1901'")}
        if not todo:
            self.state.set("dates_fixed", "0"); return 0
        total = len(todo)
        self.status(f"tarihler duzeltiliyor: 0/{total}")
        for _, sid, root in stores(self.ns, self.skip):
            if not any(s == sid for s, _ in todo):
                continue
            for f in mail_folders(root):
                try:
                    for eid, rec, cre in table_rows(f, ("ReceivedTime", "CreationTime")):
                        when = fmt_dt(rec) or fmt_dt(cre)
                        mid = todo.pop((sid, eid), None) if when else None
                        if mid:
                            db.execute("update mails set received=? where id=?", (f"{when:%Y-%m-%d %H:%M}", mid)); n += 1
                    pythoncom.PumpWaitingMessages()
                except Exception as e:
                    log.warning("tarih duzeltme, klasor atlandi: %s", str(e)[:100])
                db.commit()
                self.status(f"tarihler duzeltiliyor: {n}/{total}")
                self.alive()
        self.state.set("dates_fixed", str(n))          # bir kez yeter; bulunamayanlar Outlook'ta tasinmis/silinmis
        log.info("tarih duzeltme: %d/%d mail", n, total)
        return n

    def run(self):
        self.connect()
        log.info("Outlook'a baglandi, takip edilen: %s%s", ", ".join(self.store_map.values()),
                 f" (takip dışı: {', '.join(sorted(self.skip))})" if self.skip else "")
        if getattr(self, "adres_ids", None) is not None:
            self.backfill_recipients(self.adres_ids); return
        if self.test_limit:
            log.info("test bitti: %d mail yazildi", self.catch_up()); return
        if self.once:
            self.fix_dates(); self.unread_full(); self.catch_up(); return
        self.hook_folders()
        self.fix_dates()
        self.unread_full()
        self.catch_up()

        next_sweep = time.time() + SWEEP_SECONDS
        next_ping = time.time() + 30
        next_unread = 0
        while True:
            self.drain()
            if time.time() >= next_unread:
                self.unread_check(); next_unread = time.time() + UNREAD_SECONDS
            if time.time() >= next_ping:
                self.alive()   # Outlook kapandiysa hata -> main() bekler ve yeniden baglanir
                if self.state.get("mode", "anlik") != "anlik":
                    log.info("mod 'elle' yapildi, dinleyici kapaniyor")
                    raise SystemExit
                if read_skip(self.state) != self.skip:
                    log.info("takip edilen posta kutulari degisti, yeniden baglaniliyor")
                    raise Restart()
                next_ping = time.time() + 30
            if time.time() >= next_sweep:
                n = self.scan(recent_only=True)
                if n:
                    log.info("periyodik kontrol: %d mail eklendi", n)
                next_sweep = time.time() + SWEEP_SECONDS
            time.sleep(1)


def main():
    # --once : bir kere guncelle ve kapan ("Simdi guncelle" butonu)
    # --test N : sadece N mail yaz (deneme)
    # (arguman yok): anlik mod dinleyicisi; mod 'elle' ise hemen kapanir
    test_limit = int(sys.argv[sys.argv.index("--test") + 1]) if "--test" in sys.argv else 0
    once = "--once" in sys.argv
    if "--adres" in sys.argv:
        # --adres [id dosyasi]: eski maillere alici adreslerini ekle (bir kerelik)
        mutex = win32event.CreateMutex(None, False, r"Local\InboxRadar-Adres")
        if win32api.GetLastError() == winerror.ERROR_ALREADY_EXISTS:
            return
        pythoncom.CoInitialize()
        i = sys.argv.index("--adres")
        ids = []
        if len(sys.argv) > i + 1 and os.path.exists(sys.argv[i + 1]):
            ids = [int(x) for x in open(sys.argv[i + 1]).read().split()]
        r = Runner(once=True); r.adres_ids = ids; r.run()
        return
    mutex_name = r"Local\InboxRadar" + ("-Once" if once else "")   # oturuma ozel, kisi adi yok
    if not test_limit:
        mutex = win32event.CreateMutex(None, False, mutex_name)
        if win32api.GetLastError() == winerror.ERROR_ALREADY_EXISTS:
            return   # zaten calisiyor
    pythoncom.CoInitialize()

    if not (once or test_limit):
        st = State()
        if st.get("mode", "anlik") != "anlik":
            return   # elle mod: arka planda hicbir sey yapma

    if once or test_limit:
        try:
            Runner(test_limit, once).run()
        except Exception as e:
            log.info("guncelleme yapilamadi (%s)", str(e)[:120])
            try:
                State().set("status", f"{datetime.datetime.now():%H:%M} Outlook acik degil, guncellenemedi")
            except Exception:
                pass
            sys.exit(2)
        return

    while True:
        try:
            Runner().run()
        except SystemExit:
            return
        except Restart:
            continue
        except Exception as e:
            # Outlook kapali ya da kapandi: bekle ve yeniden dene
            log.info("Outlook bekleniyor (%s)", str(e)[:120])
            try:
                st = State()
                st.set("status", f"{datetime.datetime.now():%H:%M} Outlook bekleniyor")
                if st.get("mode", "anlik") != "anlik":
                    return
            except Exception:
                pass
            time.sleep(30)


if __name__ == "__main__":
    main()
