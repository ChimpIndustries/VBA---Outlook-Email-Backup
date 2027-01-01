"""Stand-ins for Outlook, Word and the Windows components the extractor uses,
so that the whole of OutlookEmailExtractor-VBA.txt can run in LibreOffice
Basic (see test_end_to_end.py).

Every stand-in is a Python UNO object that Basic calls like a COM object.
Each one answers exactly the properties and methods the program uses - an
unknown name is recorded, so a missing stand-in is noticed - and nothing in
the fake mailbox can be changed: any attempt is recorded as a violation.

The file system stand-in (Scripting.FileSystemObject) works on a real
folder, with Windows rules (names are not case-sensitive, "\\" separates
folders).  It can simulate a crash: at a chosen file operation it copies the
whole folder as it is at that instant - what a crash would leave behind -
and from then on every operation fails, as if Outlook had died.  The test
then runs the program again on that copy.
"""

import base64
import datetime as dt
import fnmatch
import hashlib
import json
import os
import shutil
import time

import uno
import unohelper
from com.sun.star.container import XEnumeration, XEnumerationAccess, XIndexAccess
from com.sun.star.script import XInvocation

OLE_EPOCH = dt.datetime(1899, 12, 30)
NO_DATE = 949998.0                 # Outlook's "none" date, 4501-01-01


def ole_date(when):
    if when is None:
        return NO_DATE
    return (when - OLE_EPOCH).total_seconds() / 86400.0


def from_ole(value):
    if isinstance(value, (int, float)):
        return OLE_EPOCH + dt.timedelta(days=float(value))
    if hasattr(value, "Year"):     # a UNO DateTime
        return dt.datetime(value.Year, value.Month, value.Day, value.Hours, value.Minutes, value.Seconds)
    raise TypeError("not a date: %r" % (value,))


class Crash(Exception):
    pass


class World:
    """What all the stand-ins of one run share: the folders on disk, the
    record of what happened, and the crash and fault settings."""

    def __init__(self, base, mailbox):
        self.base = base                       # a real folder; VBA paths start with it
        self.mailbox = mailbox
        self.ops = 0                           # file operations so far
        self.op_log = []
        self.crash_at = None                   # the file operation at which to crash
        self.crash_when = None                 # ... or the first one this (operation -> bool) is true for
        self.snapshot = None                   # where the folder is copied when it crashes
        self.dead = False
        self.violations = []
        self.unknown = set()
        self.asked = []
        self.answers = []                      # (text in the question, answer)
        self.stop_after = None                 # StopNow() answers True at this call
        self.stop_when = None                  # ... or once, when this (world -> bool) is first true
        self.stopped = False
        self.stop_calls = 0
        self.convert_calls = 0
        self.fail_convert = {}                 # subject, or (subject, kind) -> result (1 = failed, 2 = give up,
        #                                        4 = Word got stuck on it and was ended)
        self.fail_save_attachment = set()      # attachment names that cannot be saved
        self.fail_open_shared = set()          # .msg subjects that cannot be opened for the .eml
        self.locked = set()                    # lower-case real paths that cannot be moved, replaced or deleted
        self.fail_move = None                  # (from, to) -> True: this file move fails
        self.fail_delete = None                # path -> True: this file cannot be deleted
        self.unreadable = set()                # names of files that cannot be read
        self.opened = []                       # what Shell.Application was asked to open
        self.table_mode = "works"              # None: no tables; "raise", "garbage": tables that cannot be used
        self.short_ids = False                 # True: tables give another EntryID than the email itself has
        self.list_dates_off = 0                # tables give dates that are this many seconds off
        self.on_open = None                    # called with (world, EntryID) before an email is opened by its ID
        self.fail_open_item = set()            # EntryIDs that cannot be opened ("*" = none can)
        self.no_parent = set()                 # EntryIDs of emails that do not tell their folder
        self.on_sync = None                    # called when Outlook is asked to send and receive
        self.sync_calls = 0
        self.offline = False
        self.cached = False                    # Outlook keeps a copy of the mailbox (Cached Exchange Mode)
        self.header_only = set()               # EntryIDs of emails Outlook has only the header of
        self.progress = []                     # what the progress window showed: (phase, percent, line, step)
        self.fail_display = False              # True: bringing the progress window up to date fails
        self.window, self.looks = None, []     # the progress window's document, and what it showed (see H_Window)
        self.slow_convert = {}                 # subject -> how many seconds Word takes for it
        self.session = FakeSession(self, mailbox)

    # ----- operations and crashes
    def alive(self):
        if self.dead:
            raise Crash("Outlook stopped (a simulated crash)")

    def op(self, what):
        self.alive()
        self.ops += 1
        self.op_log.append(what)
        if (self.crash_at is not None and self.ops == self.crash_at) or \
                (self.crash_when is not None and self.crash_when(what)):
            if self.snapshot:
                shutil.copytree(self.base, self.snapshot, symlinks=True)
            self.dead = True
            raise Crash("Outlook stopped (a simulated crash) at " + what)

    # ----- paths: VBA uses "\", the disk "/", and Windows ignores case
    def real(self, path):
        p = str(path).replace("\\", "/")
        while "//" in p:
            p = p.replace("//", "/")
        if not p.startswith("/"):
            raise OSError("Path not found: " + str(path))
        parts = [x for x in p.split("/") if x]
        cur = "/"
        for i, part in enumerate(parts):
            cand = os.path.join(cur, part)
            if not os.path.exists(cand) and os.path.isdir(cur):
                low = part.lower()
                for name in os.listdir(cur):
                    if name.lower() == low:
                        cand = os.path.join(cur, name)
                        break
            cur = cand
        return cur

    def check_unlocked(self, real_path):
        if real_path.lower() in self.locked:
            raise OSError("Permission denied")


# ---------------------------------------------------------------------- the UNO plumbing
class Fake(unohelper.Base, XInvocation):
    """A COM-like object for Basic: PROPS can be read, WRITABLE also set,
    METHODS called.  Property X is p_X(), its setter s_X(v), method Y m_Y(...)."""
    PROPS = ()
    WRITABLE = ()
    METHODS = ()
    MAILBOX = False                    # True: part of the mailbox, which must never change

    def __init_subclass__(cls, **kw):
        super().__init_subclass__(**kw)
        cls._props = {n.lower(): n for n in cls.PROPS}
        cls._writable = {n.lower(): n for n in cls.WRITABLE}
        cls._methods = {n.lower(): n for n in cls.METHODS}

    def __init__(self, world):
        self.world = world

    def getIntrospection(self):
        return None

    def hasMethod(self, name):
        found = name.lower() in self._methods
        if not found and name.lower() not in self._props:
            self.world.unknown.add(type(self).__name__ + "." + name)
        return found

    def hasProperty(self, name):
        return name.lower() in self._props

    def invoke(self, name, params, out_index, out_values):
        self.world.alive()
        real = self._methods.get(name.lower())
        if real is None:
            self.world.unknown.add(type(self).__name__ + "." + name + "()")
            raise RuntimeError("%s has no method %s" % (type(self).__name__, name))
        return (getattr(self, "m_" + real)(*params), (), ())

    def getValue(self, name):
        self.world.alive()
        real = self._props.get(name.lower())
        if real is None:
            self.world.unknown.add(type(self).__name__ + "." + name)
            raise RuntimeError("%s has no property %s" % (type(self).__name__, name))
        return getattr(self, "p_" + real)()

    def setValue(self, name, value):
        self.world.alive()
        real = self._writable.get(name.lower())
        if real is None:
            if self.MAILBOX:
                self.world.violations.append("%s.%s was set" % (type(self).__name__, name))
            else:
                self.world.unknown.add(type(self).__name__ + "." + name + " (set)")
            raise RuntimeError("%s.%s cannot be set" % (type(self).__name__, name))
        getattr(self, "s_" + real)(value)


class Enum(unohelper.Base, XEnumeration):
    def __init__(self, items):
        self.items = list(items)
        self.i = 0

    def hasMoreElements(self):
        return self.i < len(self.items)

    def nextElement(self):
        self.i += 1
        return self.items[self.i - 1]


class Coll(Fake, XIndexAccess, XEnumerationAccess):
    """A collection: .Count, .Item(1 ...) and For Each."""
    PROPS = ("Count",)
    METHODS = ("Item",)

    def __init__(self, world, items, mailbox=False):
        super().__init__(world)
        self.items = list(items)
        self.MAILBOX = mailbox

    def p_Count(self):
        return len(self.items)

    def m_Item(self, i):
        if isinstance(i, str):
            for x in self.items:
                if getattr(x, "name", "").lower() == i.lower():
                    return x
            raise RuntimeError("not found: " + i)
        return self.items[int(i) - 1]

    def getCount(self):
        return len(self.items)

    def getByIndex(self, i):
        return self.items[i]

    def getElementType(self):
        return uno.getTypeByName("any")

    def hasElements(self):
        return bool(self.items)

    def createEnumeration(self):
        # (An exception here would end the whole Basic call in LibreOffice instead of
        # raising an error the program can handle, as Outlook does.  After a crash
        # an empty list does the same job: the run ends.)
        return Enum([] if self.world.dead else self.items)


# ---------------------------------------------------------------------- the progress window's document
class Loose(Fake):
    """Something in Word that only its looks matter of: keeps whatever is set on it, by its name.
    (A stand-in cannot be handed to another one: the test has the program hand over its .Number.)"""
    def __init__(self, world, doc):
        super().__init__(world)
        self.doc, self.values = doc, {}
        doc.all.append(self)
        self.number = len(doc.all) - 1

    def hasMethod(self, name):
        return name in ("Cell", "Rows", "MoveEnd", "Collapse")

    def hasProperty(self, name):
        return not self.hasMethod(name)

    def invoke(self, name, params, out_index, out_values):
        if name in ("MoveEnd", "Collapse"):
            return (None, (), ())
        return (self.values.setdefault((name,) + tuple(int(p) for p in params), Loose(self.world, self.doc)), (), ())

    def getValue(self, name):
        return self.number if name == "Number" else self.values.setdefault(name, Loose(self.world, self.doc))

    def setValue(self, name, value):
        self.doc.change(name)
        self.values[name] = value


class WindowText(Loose):
    """The text of the document, or of one of its paragraphs (without its mark)."""
    def setValue(self, name, value):
        super().setValue(name, value)
        if name == "Text" and self is self.doc.content:
            self.doc.paragraphs = [WindowText(self.world, self.doc) for _ in value.split("\r")]
            for paragraph, text in zip(self.doc.paragraphs, value.split("\r")):
                paragraph.values["Text"] = text
        elif name == "Text" and "\r" in value:
            raise RuntimeError("a slot of the window got a second paragraph")

    def getValue(self, name):
        return self if name == "Range" else super().getValue(name)


class WindowDoc(Fake):
    """The Word document of the progress window: what the program uses of it.  As in Word,
    nothing in it can be changed while it is protected."""
    PROPS = ("Name", "Content", "ProtectionType", "Saved")
    WRITABLE = ("Saved",)
    METHODS = ("Paragraphs", "Bookmarks", "Tables", "Windows", "Unprotect", "Protect", "UndoClear")

    def __init__(self, world):
        super().__init__(world)
        self.protected, self.saved, self.all = False, True, []
        self.content = WindowText(world, self)
        self.paragraphs, self.marks, self.changes = [], {}, []
        self.table, self.window = Loose(world, self), Loose(world, self)

    def change(self, what):
        if what != "Caption":                      # (the title of the window is not in the document)
            if self.protected:
                raise RuntimeError("This method or property is not available because the document is a protected document.")
            self.saved = False
        self.changes.append(what)

    def p_Name(self): return "Document1"
    def p_Content(self): return self.content
    def p_ProtectionType(self): return 3 if self.protected else -1
    def p_Saved(self): return self.saved
    def s_Saved(self, value): self.saved = bool(value)
    def m_Paragraphs(self, i): return self.paragraphs[int(i) - 1]
    def m_UndoClear(self): pass

    def m_Windows(self, i): return self.window

    def m_Unprotect(self):
        self.protected = False

    def m_Protect(self, kind):
        if self.protected:
            raise RuntimeError("the document is protected already")
        self.protected = int(kind) == 3

    def m_Tables(self, i=None):
        return WindowTables(self.world, self) if i is None else self.table

    def m_Bookmarks(self, name=None):
        return WindowMarks(self.world, self) if name is None else self.marks[name]

    def look(self):
        """What a person sees: the title of the window, the text and colour of each slot, the bar in percent."""
        seen = {name: (text.values["Text"], text.getValue("Font").values.get("Color")) for name, text in self.marks.items()}
        seen["title"] = self.window.values.get("Caption")
        seen["bar"] = self.table.values[("Cell", 1, 1)].values.get("PreferredWidth")
        seen["changes"] = len(self.changes)
        return seen


class WindowMarks(Fake):
    METHODS = ("Add",)

    def __init__(self, world, doc):
        super().__init__(world)
        self.doc = doc

    def m_Add(self, name, text):
        self.doc.change("Bookmarks")
        self.doc.marks[name] = self.doc.all[int(text)]


class WindowTables(Fake):
    METHODS = ("Add",)

    def __init__(self, world, doc):
        super().__init__(world)
        self.doc = doc

    def m_Add(self, where, rows, columns):
        self.doc.change("Tables")
        return self.doc.table


# ---------------------------------------------------------------------- the hooks (mTestHooks)
class Hooks(Fake):
    PROPS = ("Session", "Window")
    METHODS = ("NewObject", "Ask", "Convert", "StopNow", "NativePath", "Shown", "Look")

    def p_Window(self):
        self.world.window = WindowDoc(self.world)
        return self.world.window

    def m_Look(self):
        self.world.looks.append(self.world.window.look())

    def m_Shown(self, phase, percent, line, step):
        if self.world.fail_display:
            raise RuntimeError("Overflow")
        self.world.progress.append((phase, int(percent), line, step))

    def m_NativePath(self, path):
        """VBA's own Open and Kill: LibreOffice on Linux does not treat "\\" as a separator."""
        self.world.alive()
        return self.world.real(path)

    def p_Session(self):
        return self.world.session

    def m_NewObject(self, prog_id):
        self.world.alive()
        kinds = {"scripting.filesystemobject": FakeFso, "scripting.dictionary": FakeDict,
                 "adodb.stream": FakeStream, "shell.application": FakeShell, "word.application": FakeWord}
        cls = kinds.get(prog_id.lower())
        if cls is None:
            raise RuntimeError("ActiveX component can't create object: " + prog_id)
        return cls(self.world)

    def m_Ask(self, prompt, buttons):
        self.world.asked.append(prompt)
        for text, answer in self.world.answers:
            if text in prompt:
                return answer
        kind = int(buttons) & 7
        return {0: 1, 1: 1, 3: 6, 4: 6}.get(kind, 1)          # OK / Yes

    def m_Convert(self, kind, src, dst, subject):
        """Stands in for Word, Excel and PowerPoint: writes a small, valid PDF."""
        self.world.op("Convert %s (kind %d) %s" % (os.path.basename(str(dst)), int(kind), subject))
        self.world.convert_calls += 1
        time.sleep(self.world.slow_convert.get(subject, 0))
        result = self.world.fail_convert.get((subject, int(kind)), self.world.fail_convert.get(subject))
        if result:
            return result
        write_pdf(self.world.real(dst), "%s (kind %d) %s" % (subject, int(kind), os.path.basename(str(src))))
        return 0

    def m_StopNow(self):
        """"The progress window was closed" - once, as a person closes it once."""
        w = self.world
        w.stop_calls += 1
        if w.stop_when is not None and not w.stopped and w.stop_when(w):
            w.stopped = True
            return True
        return w.stop_after is not None and w.stop_calls == w.stop_after


_PDF_CACHE = {}


def write_pdf(path, text):
    """A real one-page PDF of more than 2 KB (the program checks the size)."""
    import pymupdf
    if text not in _PDF_CACHE:
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text((72, 72), text[:90])
        page.insert_text((72, 100), "x" * 80)
        doc.set_metadata({"title": text[:200], "subject": "padding " * 300})
        _PDF_CACHE[text] = doc.tobytes()
    with open(path, "wb") as fh:
        fh.write(_PDF_CACHE[text])


# ---------------------------------------------------------------------- Scripting.Dictionary
class FakeDict(Fake):
    PROPS = ("Count", "CompareMode")
    WRITABLE = ("CompareMode",)
    METHODS = ("Add", "Exists", "Remove", "Item", "Keys", "Items", "RemoveAll")

    def __init__(self, world):
        super().__init__(world)
        self.mode = 0
        self.data = {}

    def norm(self, k):
        if isinstance(k, str):
            return ("s", k.lower() if self.mode == 1 else k)
        if isinstance(k, bool):
            return ("b", k)
        if isinstance(k, (int, float)):
            return ("n", float(k))
        return ("o", id(k))

    def p_Count(self):
        return len(self.data)

    def p_CompareMode(self):
        return self.mode

    def s_CompareMode(self, v):
        if self.data:
            raise RuntimeError("Invalid procedure call")
        self.mode = int(v)

    def m_Add(self, k, v):
        n = self.norm(k)
        if n in self.data:
            raise RuntimeError("This key is already associated with an element of this collection")
        self.data[n] = (k, v)

    def m_Exists(self, k):
        return self.norm(k) in self.data

    def m_Remove(self, k):
        n = self.norm(k)
        if n not in self.data:
            raise RuntimeError("Element not found")
        del self.data[n]

    def m_Item(self, k):
        n = self.norm(k)
        if n not in self.data:
            self.data[n] = (k, None)                     # (as Scripting.Dictionary does)
        return self.data[n][1]

    def m_Keys(self):
        return tuple(k for k, _ in self.data.values())

    def m_Items(self):
        return tuple(v for _, v in self.data.values())

    def m_RemoveAll(self):
        self.data.clear()


# ---------------------------------------------------------------------- Scripting.FileSystemObject
def _split_name(path):
    p = str(path)
    i = max(p.rfind("\\"), p.rfind("/"))
    return (p[:i], p[i + 1:]) if i >= 0 else ("", p)


class FakeFso(Fake):
    METHODS = ("FileExists", "FolderExists", "CreateFolder", "CopyFile", "MoveFile", "DeleteFile",
               "DeleteFolder", "MoveFolder", "GetFolder", "GetFile", "GetFileName", "GetBaseName",
               "GetExtensionName", "GetParentFolderName", "OpenTextFile", "CreateTextFile",
               "GetSpecialFolder", "GetDriveName", "GetDrive")

    def r(self, path):
        return self.world.real(path)

    def m_FileExists(self, p):
        self.world.alive()
        return os.path.isfile(self.r(p))

    def m_FolderExists(self, p):
        self.world.alive()
        return os.path.isdir(self.r(p))

    def m_CreateFolder(self, p):
        self.world.op("CreateFolder " + str(p))
        rp = self.r(p)
        if os.path.exists(rp):
            raise RuntimeError("File already exists")
        if not os.path.isdir(os.path.dirname(rp)):
            raise RuntimeError("Path not found")
        os.mkdir(rp)
        return FolderObj(self.world, str(p))

    def m_CopyFile(self, src, dst, overwrite=True):
        self.world.op("CopyFile %s -> %s" % (src, dst))
        rs, rd = self.r(src), self.r(dst)
        if not os.path.isfile(rs):
            raise RuntimeError("File not found")
        if os.path.isdir(rd):
            raise RuntimeError("Permission denied")
        if os.path.exists(rd):
            if not overwrite:
                raise RuntimeError("File already exists")
            self.world.check_unlocked(rd)
        if not os.path.isdir(os.path.dirname(rd)):
            raise RuntimeError("Path not found")
        shutil.copyfile(rs, rd)
        shutil.copystat(rs, rd)

    def m_MoveFile(self, src, dst):
        self.world.op("MoveFile %s -> %s" % (src, dst))
        rs, rd = self.r(src), self.r(dst)
        if not os.path.isfile(rs):
            raise RuntimeError("File not found")
        if os.path.exists(rd) and os.path.normcase(rs) != os.path.normcase(rd):
            if rd.lower() != rs.lower():
                raise RuntimeError("File already exists")
        if not os.path.isdir(os.path.dirname(rd)):
            raise RuntimeError("Path not found")
        self.world.check_unlocked(rs)
        if self.world.fail_move and self.world.fail_move(str(src), str(dst)):
            raise RuntimeError("Permission denied")
        os.rename(rs, rd)

    def _matches(self, spec, want_dir):
        parent, name = _split_name(spec)
        rparent = self.r(parent)
        if any(c in name for c in "*?"):
            if not os.path.isdir(rparent):
                return []
            return [os.path.join(rparent, n) for n in sorted(os.listdir(rparent))
                    if fnmatch.fnmatch(n.lower(), name.lower())
                    and os.path.isdir(os.path.join(rparent, n)) == want_dir]
        rp = self.r(spec)
        ok = os.path.isdir(rp) if want_dir else os.path.isfile(rp)
        return [rp] if ok else []

    def m_DeleteFile(self, spec, force=False):
        self.world.op("DeleteFile " + str(spec))
        found = self._matches(spec, False)
        if not found:
            raise RuntimeError("File not found")
        for rp in found:
            self.world.check_unlocked(rp)
        if self.world.fail_delete and self.world.fail_delete(str(spec)):
            raise RuntimeError("Permission denied")
        for rp in found:
            os.remove(rp)

    def m_DeleteFolder(self, spec, force=False):
        self.world.op("DeleteFolder " + str(spec))
        found = self._matches(spec, True)
        if not found:
            raise RuntimeError("Path not found")
        for rp in found:
            for d, _, files in os.walk(rp):
                for f in files:
                    self.world.check_unlocked(os.path.join(d, f))
        for rp in found:
            shutil.rmtree(rp)

    def m_MoveFolder(self, src, dst):
        self.world.op("MoveFolder %s -> %s" % (src, dst))
        rs, rd = self.r(src), self.r(dst)
        if not os.path.isdir(rs):
            raise RuntimeError("Path not found")
        if os.path.exists(rd):
            raise RuntimeError("File already exists")
        os.rename(rs, rd)

    def m_GetFolder(self, p):
        self.world.alive()
        if not os.path.isdir(self.r(p)):
            raise RuntimeError("Path not found")
        return FolderObj(self.world, str(p))

    def m_GetFile(self, p):
        self.world.alive()
        if not os.path.isfile(self.r(p)):
            raise RuntimeError("File not found")
        return FileObj(self.world, str(p))

    def m_GetFileName(self, p):
        return _split_name(p)[1]

    def m_GetBaseName(self, p):
        name = _split_name(p)[1]
        return name.rsplit(".", 1)[0] if "." in name else name

    def m_GetExtensionName(self, p):
        name = _split_name(p)[1]
        return name.rsplit(".", 1)[1] if "." in name else ""

    def m_GetParentFolderName(self, p):
        parent = _split_name(str(p).rstrip("\\/"))[0]
        return parent if parent else ("/" if str(p).startswith("/") and str(p).strip("/") else "")

    def m_OpenTextFile(self, p, iomode=1, create=False, fmt=0):
        iomode = int(iomode)
        rp = self.r(p)
        if iomode == 1:
            self.world.alive()
            if not os.path.isfile(rp):
                raise RuntimeError("File not found")
            if os.path.basename(rp) in self.world.unreadable:
                raise RuntimeError("Permission denied")
            return TextStream(self.world, rp, "r", int(fmt) == -1)
        self.world.op("OpenTextFile(%d) %s" % (iomode, p))
        if not os.path.isfile(rp):
            if not create:
                raise RuntimeError("File not found")
            if not os.path.isdir(os.path.dirname(rp)):
                raise RuntimeError("Path not found")
        else:
            self.world.check_unlocked(rp)
        return TextStream(self.world, rp, "a" if iomode == 8 else "w", int(fmt) == -1)

    def m_CreateTextFile(self, p, overwrite=True, unicode=False):
        self.world.op("CreateTextFile " + str(p))
        rp = self.r(p)
        if os.path.exists(rp):
            if not overwrite:
                raise RuntimeError("File already exists")
            self.world.check_unlocked(rp)
        if not os.path.isdir(os.path.dirname(rp)):
            raise RuntimeError("Path not found")
        return TextStream(self.world, rp, "w", bool(unicode))

    def m_GetSpecialFolder(self, n):
        path = self.world.base + "/Temp"
        os.makedirs(path, exist_ok=True)
        return FolderObj(self.world, path)

    def m_GetDriveName(self, p):
        return ""

    def m_GetDrive(self, name):
        return DriveObj(self.world)


class DriveObj(Fake):
    PROPS = ("FreeSpace", "FileSystem", "AvailableSpace")

    def p_FreeSpace(self):
        return 500.0 * 1024 ** 3

    def p_AvailableSpace(self):
        return 500.0 * 1024 ** 3

    def p_FileSystem(self):
        return "NTFS"


class FileObj(Fake):
    PROPS = ("Path", "Name", "Size", "DateLastModified", "ShortPath", "ShortName")

    def __init__(self, world, path):
        super().__init__(world)
        self.path = path
        self.name = _split_name(path)[1]

    def p_Path(self):
        return self.path

    def p_Name(self):
        return self.name

    def p_ShortPath(self):
        return self.path

    def p_ShortName(self):
        return self.name

    def p_Size(self):
        return float(os.path.getsize(self.world.real(self.path)))

    def p_DateLastModified(self):
        return ole_date(dt.datetime.fromtimestamp(os.path.getmtime(self.world.real(self.path))))


class FolderObj(Fake):
    PROPS = ("Path", "Name", "ShortPath", "Files", "SubFolders")

    def __init__(self, world, path):
        super().__init__(world)
        self.path = str(path).rstrip("\\/") or str(path)
        self.name = _split_name(self.path)[1]

    def p_Path(self):
        return self.path

    def p_Name(self):
        return self.name

    def p_ShortPath(self):
        return self.path

    def _children(self, want_dir):
        rp = self.world.real(self.path)
        names = sorted(os.listdir(rp))
        return [n for n in names if os.path.isdir(os.path.join(rp, n)) == want_dir]

    def p_Files(self):
        return Coll(self.world, [FileObj(self.world, self.path + "\\" + n) for n in self._children(False)])

    def p_SubFolders(self):
        return Coll(self.world, [FolderObj(self.world, self.path + "\\" + n) for n in self._children(True)])


class TextStream(Fake):
    PROPS = ("AtEndOfStream", "Line")
    METHODS = ("ReadLine", "ReadAll", "SkipLine", "Read", "Write", "WriteLine", "WriteBlankLines", "Close")

    def __init__(self, world, real_path, mode, unicode):
        super().__init__(world)
        self.rp = real_path
        self.mode = mode
        self.unicode = unicode
        self.closed = False
        self.line = 1
        if mode == "r":
            with open(real_path, "rb") as fh:
                data = fh.read()
            if unicode or data[:2] == b"\xff\xfe":
                text = data[2:].decode("utf-16-le", "replace") if data[:2] == b"\xff\xfe" else \
                    data.decode("utf-16-le", "replace")
            else:
                text = data.decode("cp1252", "replace")
            self.text = text
            self.pos = 0
        else:
            exists = os.path.isfile(real_path)
            if mode == "w" or not exists:
                with open(real_path, "wb") as fh:
                    if unicode:
                        fh.write(b"\xff\xfe")
            elif unicode and os.path.getsize(real_path) == 0:
                with open(real_path, "ab") as fh:
                    fh.write(b"\xff\xfe")

    def _enc(self, s):
        return str(s).encode("utf-16-le") if self.unicode else str(s).encode("cp1252", "replace")

    def p_AtEndOfStream(self):
        return self.pos >= len(self.text)

    def p_Line(self):
        return self.line

    def m_ReadLine(self):
        if self.pos >= len(self.text):
            raise RuntimeError("Input past end of file")
        end = self.text.find("\n", self.pos)
        if end < 0:
            line, self.pos = self.text[self.pos:], len(self.text)
        else:
            line, self.pos = self.text[self.pos:end], end + 1
        self.line += 1
        return line[:-1] if line.endswith("\r") else line

    def m_SkipLine(self):
        self.m_ReadLine()

    def m_ReadAll(self):
        rest, self.pos = self.text[self.pos:], len(self.text)
        return rest

    def m_Read(self, n):
        rest = self.text[self.pos:self.pos + int(n)]
        self.pos += len(rest)
        return rest

    def _write(self, s):
        if self.closed:
            raise RuntimeError("Bad file mode")
        self.world.op("Write " + os.path.basename(self.rp))
        with open(self.rp, "ab") as fh:
            fh.write(self._enc(s))

    def m_Write(self, s):
        self._write(s)

    def m_WriteLine(self, s=""):
        self._write(str(s) + "\r\n")

    def m_WriteBlankLines(self, n):
        self._write("\r\n" * int(n))

    def m_Close(self):
        self.closed = True


# ---------------------------------------------------------------------- ADODB.Stream, Shell.Application
class FakeStream(Fake):
    PROPS = ("Type", "Charset", "Size", "Position", "EOS")
    WRITABLE = ("Type", "Charset", "Position")
    METHODS = ("Open", "Close", "LoadFromFile", "SaveToFile", "Read", "ReadText", "Write", "WriteText")

    def __init__(self, world):
        super().__init__(world)
        self.type, self.charset, self.data, self.pos = 2, "unicode", b"", 0

    def p_Type(self):
        return self.type

    def s_Type(self, v):
        self.type = int(v)

    def p_Charset(self):
        return self.charset

    def s_Charset(self, v):
        self.charset = str(v)

    def p_Size(self):
        return len(self.data)

    def p_Position(self):
        return self.pos

    def s_Position(self, v):
        self.pos = int(v)

    def p_EOS(self):
        return self.pos >= len(self.data)

    def m_Open(self, *a):
        self.data, self.pos = b"", 0

    def m_Close(self):
        pass

    def m_LoadFromFile(self, p):
        self.world.alive()
        with open(self.world.real(p), "rb") as fh:
            self.data = fh.read()
        self.pos = 0

    def m_SaveToFile(self, p, opt=1):
        self.world.op("SaveToFile " + str(p))
        rp = self.world.real(p)
        if os.path.exists(rp) and int(opt) != 2:
            raise RuntimeError("Write to file failed")
        with open(rp, "wb") as fh:
            fh.write(self.data)

    def m_Read(self, n=-1):
        n = len(self.data) - self.pos if int(n) < 0 else int(n)
        chunk = self.data[self.pos:self.pos + n]
        self.pos += len(chunk)
        return tuple(chunk)                     # (Basic gets an array of numbers 0 ... 255)

    def m_ReadText(self, n=-1):
        return self.data.decode(self.charset)

    def m_Write(self, b):
        self.data += bytes((int(x) & 255) for x in b)
        self.pos = len(self.data)

    def m_WriteText(self, s):
        enc = "utf-8" if self.charset.lower() == "utf-8" else "utf-16-le"
        prefix = b"\xef\xbb\xbf" if enc == "utf-8" and not self.data else b""
        self.data += prefix + str(s).encode(enc)
        self.pos = len(self.data)


class FakeShell(Fake):
    METHODS = ("Namespace", "Open", "BrowseForFolder")

    def m_Namespace(self, path):
        return ShellFolder(self.world, str(path))

    def m_Open(self, path):
        self.world.opened.append(str(path))

    def m_BrowseForFolder(self, *a):
        return None


class ShellFolder(Fake):
    METHODS = ("ParseName",)

    def __init__(self, world, path):
        super().__init__(world)
        self.path = path

    def m_ParseName(self, name):
        rp = self.world.real(self.path + "\\" + str(name))
        if not os.path.exists(rp):
            return None
        return ShellItem(self.world, rp)


class ShellItem(Fake):
    PROPS = ("ModifyDate", "Name", "Path")
    WRITABLE = ("ModifyDate",)

    def __init__(self, world, rp):
        super().__init__(world)
        self.rp = rp

    def p_Name(self):
        return os.path.basename(self.rp)

    def p_Path(self):
        return self.rp

    def p_ModifyDate(self):
        return ole_date(dt.datetime.fromtimestamp(os.path.getmtime(self.rp)))

    def s_ModifyDate(self, value):
        self.world.op("ModifyDate " + os.path.basename(self.rp))
        t = from_ole(value).timestamp()
        os.utime(self.rp, (t, t))


# ---------------------------------------------------------------------- Word (only started and quit)
class FakeWord(Fake):
    PROPS = ("Visible", "DisplayAlerts", "AutomationSecurity", "ScreenUpdating", "Documents", "Options")
    WRITABLE = ("Visible", "DisplayAlerts", "AutomationSecurity", "ScreenUpdating")
    METHODS = ("Quit",)

    def __init__(self, world):
        super().__init__(world)
        self.values = {"Visible": False, "DisplayAlerts": -1, "AutomationSecurity": 1, "ScreenUpdating": True}
        self.docs = WordDocs(world)
        self.options = WordOptions(world)

    def __getattr__(self, name):
        if name.startswith("p_") and name[2:] in ("Visible", "DisplayAlerts", "AutomationSecurity", "ScreenUpdating"):
            return lambda: self.values[name[2:]]
        if name.startswith("s_") and name[2:] in self.values:
            return lambda v: self.values.__setitem__(name[2:], v)
        raise AttributeError(name)

    def p_Documents(self):
        return self.docs

    def p_Options(self):
        return self.options

    def m_Quit(self, *a):
        pass


class WordDocs(Fake):
    PROPS = ("Count",)
    METHODS = ("Add",)

    def p_Count(self):
        return 0


class WordOptions(Fake):
    PROPS = ("UpdateLinksAtOpen",)
    WRITABLE = ("UpdateLinksAtOpen",)

    def __init__(self, world):
        super().__init__(world)
        self.v = True

    def p_UpdateLinksAtOpen(self):
        return self.v

    def s_UpdateLinksAtOpen(self, v):
        self.v = bool(v)


# ---------------------------------------------------------------------- the mailbox
PR = "http://schemas.microsoft.com/mapi/proptag/"
PR_SENDER_SMTP = PR + "0x5D01001F"
PR_ATTACH_CONTENT_ID = PR + "0x3712001F"
PR_NATIVE_BODY_INFO = PR + "0x10160003"
PR_MESSAGE_FLAGS = PR + "0x0E070003"
PR_INTERNET_MESSAGE_ID = PR + "0x1035001F"
PR_IN_REPLY_TO_ID = PR + "0x1042001F"
PR_INTERNET_REFERENCES = PR + "0x1039001F"
PR_SMTP_ADDRESS = PR + "0x39FE001F"
PR_SEARCH_KEY = PR + "0x300B0102"


class Mailbox:
    """The fake mail data: stores of folders of emails (plain Python data)."""

    def __init__(self, accounts=("me@example.com",), utc_offset_minutes=60):
        self.accounts = list(accounts)
        self.stores = []                       # FolderData trees, one per store
        self.old_ids = {}                      # the EntryID an email had before it moved -> the one it has now
        self.offset = utc_offset_minutes

    def add_store(self, name, store_id):
        root = FolderData(name, None, store_id, kind="root")
        self.stores.append(root)
        return root

    def all_items(self):
        for root in self.stores:
            for f in root.walk():
                for it in f.items:
                    yield f, it

    def move(self, entry_id, target, new_id=None, old_id_opens=False):
        """Moves an email to another folder.  In a data file it keeps its EntryID; in an
        Exchange or Microsoft 365 mailbox it gets a new one (new_id).  old_id_opens: Outlook
        still finds it by the ID it had."""
        source, it = next((f, it) for f, it in self.all_items() if it["EntryID"] == entry_id)
        source.items.remove(it)
        target.items.append(it)
        if new_id:
            it["EntryID"] = new_id
            if old_id_opens:
                self.old_ids[entry_id] = new_id
        return it

    def copy(self, entry_id, target, new_id):
        """Copies an email: the copy has the same search key and message ID."""
        it = json.loads(json.dumps(next(it for _, it in self.all_items() if it["EntryID"] == entry_id)))
        it["EntryID"] = new_id
        target.items.append(it)
        return it


class FolderData:
    def __init__(self, name, parent, store_id, kind="mail", default_type=None):
        self.name = name
        self.parent = parent
        self.store_id = store_id
        self.kind = kind                       # mail, inbox, sent, outbox, junk, root, calendar ...
        self.items = []
        self.children = []
        self.searches = []                     # search folders (of a store's root): their items lie elsewhere
        self.entry_id = "F%s-%s" % (store_id, abs(hash((name, id(self)))) % 10 ** 8)
        self.default_type = 1 if kind == "calendar" else 0

    def add(self, name, kind="mail"):
        f = FolderData(name, self, self.store_id, kind)
        self.children.append(f)
        return f

    def add_search(self, name, items):
        """A search folder: it shows emails of other folders."""
        f = FolderData(name, self, self.store_id, "search")
        f.items = list(items)
        self.searches.append(f)
        return f

    def walk(self):
        yield self
        for c in self.children:
            yield from c.walk()

    def path(self):
        parts = []
        f = self
        while f is not None:
            parts.append(f.name)
            f = f.parent
        return "\\\\" + "\\".join(reversed(parts))

    def store_root(self):
        f = self
        while f.parent is not None:
            f = f.parent
        return f


DEFAULT_FOLDER_KINDS = {4: "outbox", 5: "sent", 6: "inbox", 3: "deleted", 16: "drafts", 23: "junk",
                        19: "conflicts", 20: "syncissues", 21: "localfailures", 22: "serverfailures", 25: "rss"}


def email_data(entry_id, subject, sender=("Ann Sender", "ann@example.com"), to=(("Me", "me@example.com"),),
               cc=(), received=dt.datetime(2019, 3, 14, 9, 12, 5), sent=None, body="Hello", html=None,
               attachments=(), message_id=None, importance=1, categories="", body_format=None, message_class=None):
    """One email, as plain data (what its .msg file holds)."""
    if body_format is None:
        body_format = 2 if html else 1
    return {
        "EntryID": entry_id, "Subject": subject, "SenderName": sender[0], "SenderEmailAddress": sender[1],
        "Recipients": [[n, a, 1] for n, a in to] + [[n, a, 2] for n, a in cc],
        "ReceivedTime": received.isoformat() if received else None,
        "SentOn": (sent or (received - dt.timedelta(minutes=3) if received else None)).isoformat()
        if (sent or received) else None,
        "CreationTime": (received or sent or dt.datetime(2019, 1, 1)).isoformat(),
        "Body": body, "HTMLBody": html or "", "BodyFormat": body_format, "Importance": importance,
        "Categories": categories, "MessageID": message_id or "<%s@mail.example.com>" % entry_id,
        "SearchKey": hashlib.sha1(entry_id.encode("utf-8")).hexdigest()[:32],
        "MessageClass": message_class or "IPM.Note",
        "Attachments": [{"FileName": a[0], "Data": base64.b64encode(a[1]).decode("ascii"),
                         "Type": a[2] if len(a) > 2 else 1, "ContentId": a[3] if len(a) > 3 else ""}
                        for a in attachments],
    }


def msg_bytes(data):
    """What SaveAs(..., olMSGUnicode) writes for an email: its exact copy.  (An EntryID
    belongs to a mailbox, so a .msg file has none.)"""
    data = {k: v for k, v in data.items() if k != "EntryID"}
    return ("FAKE-MSG\r\n" + json.dumps(data, sort_keys=True, ensure_ascii=True, indent=1)).encode("ascii")


def msg_from_bytes(raw):
    if not raw.startswith(b"FAKE-MSG\r\n"):
        raise RuntimeError("Cannot open file: it is not an Outlook item")
    return json.loads(raw[10:].decode("ascii"))


class FakeSession(Fake):
    PROPS = ("Stores", "Accounts", "Offline", "ExchangeConnectionMode")
    METHODS = ("GetDefaultFolder", "GetFolderFromID", "GetItemFromID", "OpenSharedItem", "PickFolder",
               "SendAndReceive")
    MAILBOX = True

    def p_Offline(self):
        return self.world.offline

    def p_ExchangeConnectionMode(self):
        return 200 if self.world.offline else 700

    def m_SendAndReceive(self, show_progress):
        self.world.op("SendAndReceive")
        if any(f.kind == "outbox" and f.items for root in self.mb.stores for f in root.walk()):
            self.world.violations.append("Send/Receive with mail waiting in the Outbox: it would be sent")
        self.world.sync_calls += 1
        if self.world.on_sync:
            self.world.on_sync()

    def __init__(self, world, mailbox):
        super().__init__(world)
        self.mb = mailbox
        self.folder_objs = {}
        self.item_objs = {}

    def folder(self, data):
        if id(data) not in self.folder_objs:
            self.folder_objs[id(data)] = FakeFolder(self.world, self, data)
        return self.folder_objs[id(data)]

    def item(self, folder_data, data):
        key = data["EntryID"]
        if key not in self.item_objs:
            self.item_objs[key] = FakeItem(self.world, data, parent=None)
        self.item_objs[key].parent = self.folder(folder_data)     # (it may have been moved since)
        return self.item_objs[key]

    def default_folder(self, root, n):
        kind = DEFAULT_FOLDER_KINDS.get(int(n))
        for f in root.walk():
            if kind and f.kind == kind:
                return self.folder(f)
        raise RuntimeError("The attempted operation failed. An object could not be found.")

    def p_Stores(self):
        return Coll(self.world, [FakeStore(self.world, self, r) for r in self.mb.stores
                                 if not getattr(r, "removed", False)], mailbox=True)

    def p_Accounts(self):
        return Coll(self.world, [FakeAccount(self.world, a) for a in self.mb.accounts], mailbox=True)

    def m_GetDefaultFolder(self, n):
        return self.default_folder(self.mb.stores[0], n)

    def open_stores(self, sid):
        """The mailbox or data file with this StoreID, if it is open in Outlook; the default one if none is given."""
        return [r for r in self.mb.stores if not getattr(r, "removed", False) and r.store_id == (sid or self.mb.stores[0].store_id)]

    def m_GetFolderFromID(self, eid, sid=""):
        for root in self.open_stores(sid):
            for f in list(root.walk()) + root.searches:
                if f.entry_id == eid:
                    return self.folder(f)
        raise RuntimeError("The operation failed. An object could not be found.")

    def m_GetItemFromID(self, eid, sid=""):
        eid = eid[6:] if eid.startswith("SHORT-") else eid
        if self.world.on_open:
            self.world.on_open(self.world, eid)
        if eid in self.world.fail_open_item or "*" in self.world.fail_open_item:
            raise RuntimeError("The operation failed.")
        eid = self.mb.old_ids.get(eid, eid)
        for root in self.open_stores(sid):
            for f in root.walk():
                for it in f.items:
                    if it["EntryID"] == eid:
                        return self.item(f, it)
        raise RuntimeError("The operation failed. An object could not be found.")

    def m_OpenSharedItem(self, path):
        rp = self.world.real(path)
        with open(rp, "rb") as fh:
            data = msg_from_bytes(fh.read())
        if data["Subject"] in self.world.fail_open_shared:
            raise RuntimeError("We can't open this file (injected)")
        return FakeItem(self.world, data, parent=None, shared=True)

    def m_PickFolder(self):
        return None


class FakeAccount(Fake):
    PROPS = ("SmtpAddress", "DisplayName")
    MAILBOX = True

    def __init__(self, world, addr):
        super().__init__(world)
        self.addr = addr

    def p_SmtpAddress(self):
        return self.addr

    def p_DisplayName(self):
        return self.addr


class FakeStore(Fake):
    PROPS = ("StoreID", "DisplayName", "IsCachedExchange")
    METHODS = ("GetDefaultFolder", "GetSearchFolders", "GetRootFolder")
    MAILBOX = True

    def __init__(self, world, session, root):
        super().__init__(world)
        self.session = session
        self.root = root

    def p_StoreID(self):
        return self.root.store_id

    def p_DisplayName(self):
        return self.root.name

    def p_IsCachedExchange(self):
        return self.world.cached

    def m_GetDefaultFolder(self, n):
        return self.session.default_folder(self.root, n)

    def m_GetSearchFolders(self):
        return Coll(self.world, [self.session.folder(f) for f in self.root.searches], mailbox=True)

    def m_GetRootFolder(self):
        return self.session.folder(self.root)


class FakeFolder(Fake):
    PROPS = ("Name", "FolderPath", "EntryID", "StoreID", "Store", "DefaultItemType", "Items", "Folders", "Parent")
    METHODS = ("GetTable",)
    MAILBOX = True

    def __init__(self, world, session, data):
        super().__init__(world)
        self.session = session
        self.data = data
        self.name = data.name

    def p_Name(self):
        return self.data.name

    def p_FolderPath(self):
        return self.data.path()

    def p_EntryID(self):
        return self.data.entry_id

    def p_StoreID(self):
        return self.data.store_id

    def p_Store(self):
        return FakeStore(self.world, self.session, self.data.store_root())

    def p_DefaultItemType(self):
        return self.data.default_type

    def p_Items(self):
        home = {id(it): f for f, it in self.session.mb.all_items()} if self.data.kind == "search" else {}
        return Coll(self.world, [self.session.item(home.get(id(it), self.data), it) for it in self.data.items],
                    mailbox=True)

    def p_Folders(self):
        return Coll(self.world, [self.session.folder(c) for c in self.data.children], mailbox=True)

    def p_Parent(self):
        return self.session.folder(self.data.parent) if self.data.parent else None

    def m_GetTable(self, *a):
        if self.world.table_mode in ("garbage", "raise"):
            return BrokenTable(self.world, len(self.data.items))
        if self.world.table_mode is None:
            raise RuntimeError("tables are not available here (the item-by-item way is used)")
        return FolderTable(self.world, self.data.items)


class FolderTable(Fake):
    """A folder's table as Outlook gives it: the columns asked for, some rows at
    a time, without opening an item.  (A list of rows: Basic cannot be given a
    two-dimensional array from here - see TableValue in the program.)"""
    PROPS = ("Columns", "EndOfTable")
    METHODS = ("GetArray", "GetRowCount", "GetNextRow")
    MAILBOX = True

    def __init__(self, world, items):
        super().__init__(world)
        self.items = list(items)
        self.columns = TableColumns(world)
        self.pos = 0

    def p_Columns(self):
        return self.columns

    def p_EndOfTable(self):
        return self.pos >= len(self.items)

    def m_GetRowCount(self):
        return len(self.items)

    def m_GetNextRow(self):
        self.pos += 1

    def cell(self, it, name):
        if name == "EntryID":
            return ("SHORT-" if self.world.short_ids else "") + it["EntryID"]
        if name == PR_MESSAGE_FLAGS:
            return 5 if it.get("Submitted") else 1
        if name == "Subject":
            return it["Subject"][:255] or None
        when = it[name]                          # ReceivedTime, SentOn, CreationTime
        if not when:
            return None
        return ole_date(dt.datetime.fromisoformat(when) + dt.timedelta(seconds=self.world.list_dates_off))

    def m_GetArray(self, count):
        batch = self.items[self.pos:self.pos + int(count)]
        self.pos += len(batch)
        return tuple(tuple(self.cell(it, name) for name in self.columns.names) for it in batch)


class BrokenTable(Fake):
    """A folder table whose rows come back in the wrong shape (as from a store
    that half-supports tables): the program must fall back to the item-by-item way."""
    PROPS = ("Columns", "EndOfTable")
    METHODS = ("GetArray", "GetRowCount", "GetNextRow")
    MAILBOX = True

    def __init__(self, world, n):
        super().__init__(world)
        self.n = n
        self.reads = 0

    def p_Columns(self):
        return TableColumns(self.world)

    def p_EndOfTable(self):
        return self.n == 0 or self.reads >= 10

    def m_GetRowCount(self):
        return self.n

    def m_GetArray(self, count):
        self.reads += 1
        if self.world.table_mode == "raise":
            raise RuntimeError("The operation failed (the table could not be read)")
        return tuple(("x", 1.0, 2.0, 3.0, 0) for _ in range(self.n))     # rows in the wrong shape

    def m_GetNextRow(self):
        raise RuntimeError("not available")


class TableColumns(Fake):
    METHODS = ("RemoveAll", "Add")
    MAILBOX = True

    def __init__(self, world):
        super().__init__(world)
        self.names = ["EntryID", "Subject"]

    def m_RemoveAll(self):
        self.names = []

    def m_Add(self, name):
        self.names.append(name)


class PropertyAccessor(Fake):
    METHODS = ("GetProperty", "LocalTimeToUTC")
    MAILBOX = True

    def __init__(self, world, props, offset_minutes):
        super().__init__(world)
        self.props = props
        self.offset = offset_minutes

    def m_GetProperty(self, tag):
        if tag in self.props and self.props[tag] not in (None, "", ()):
            return self.props[tag]
        raise RuntimeError("The property \"%s\" is unknown or cannot be found." % tag)

    def m_LocalTimeToUTC(self, d):
        return float(d) - self.offset / 1440.0


class FakeItem(Fake):
    PROPS = ("EntryID", "Subject", "SenderName", "SenderEmailAddress", "To", "CC", "BCC", "ReceivedTime", "SentOn",
             "CreationTime", "Importance", "Categories", "Class", "BodyFormat", "Body", "HTMLBody", "Attachments",
             "Recipients", "PropertyAccessor", "Parent", "MessageClass", "Size", "UnRead", "DownloadState")
    METHODS = ("SaveAs", "Close")
    MAILBOX = True

    def __init__(self, world, data, parent, shared=False):
        super().__init__(world)
        self.d = data
        self.parent = parent
        self.shared = shared

    def _date(self, key):
        v = self.d.get(key)
        return ole_date(dt.datetime.fromisoformat(v)) if v else NO_DATE

    def p_EntryID(self):
        return "" if self.shared else self.d["EntryID"]

    def p_Subject(self):
        return self.d["Subject"]

    def p_SenderName(self):
        return self.d["SenderName"]

    def p_SenderEmailAddress(self):
        return self.d["SenderEmailAddress"]

    def _names(self, kind):
        return "; ".join(r[0] for r in self.d["Recipients"] if r[2] == kind)

    def p_To(self):
        return self._names(1)

    def p_CC(self):
        return self._names(2)

    def p_BCC(self):
        return self._names(3)

    def p_ReceivedTime(self):
        return self._date("ReceivedTime")

    def p_SentOn(self):
        return self._date("SentOn")

    def p_CreationTime(self):
        return self._date("CreationTime")

    def p_Importance(self):
        return self.d["Importance"]

    def p_Categories(self):
        return self.d["Categories"]

    def p_Class(self):
        return 43

    def p_MessageClass(self):
        return self.d.get("MessageClass", "IPM.Note")

    def p_BodyFormat(self):
        return self.d["BodyFormat"]

    def p_Body(self):
        return self.d["Body"]

    def p_HTMLBody(self):
        if self.d["BodyFormat"] == 3 and not self.shared:
            self.world.violations.append("HTMLBody read from a rich-text mailbox item")
        return self.d["HTMLBody"] or "<html><body>%s</body></html>" % self.d["Body"]

    def p_Size(self):
        return len(msg_bytes(self.d))

    def p_UnRead(self):
        return False

    def p_DownloadState(self):
        return 0 if self.d.get("EntryID") in self.world.header_only else 1

    def p_Attachments(self):
        return Coll(self.world, [FakeAttachment(self.world, a, i + 1) for i, a in enumerate(self.d["Attachments"])],
                    mailbox=True)

    def p_Recipients(self):
        return Coll(self.world, [FakeRecipient(self.world, r) for r in self.d["Recipients"]], mailbox=True)

    def p_PropertyAccessor(self):
        return PropertyAccessor(self.world, {PR_SENDER_SMTP: self.d["SenderEmailAddress"],
                                             PR_INTERNET_MESSAGE_ID: self.d["MessageID"],
                                             PR_SEARCH_KEY: tuple(bytes.fromhex(self.d.get("SearchKey", ""))),
                                             PR_NATIVE_BODY_INFO: {1: 1, 2: 3, 3: 2}[self.d["BodyFormat"]],
                                             PR_MESSAGE_FLAGS: 1}, self.world.mailbox.offset)

    def p_Parent(self):
        if self.d.get("EntryID") in self.world.no_parent:
            raise RuntimeError("The operation failed.")
        return self.parent

    def m_SaveAs(self, path, fmt=9):
        self.world.op("SaveAs %s (%s)" % (os.path.basename(str(path)), fmt))
        rp = self.world.real(path)
        if not os.path.isdir(os.path.dirname(rp)):
            raise RuntimeError("Cannot save the file. The path does not exist.")
        with open(rp, "wb") as fh:
            if int(fmt) == 9:
                fh.write(msg_bytes(self.d))
            else:
                fh.write(("<html><body>%s</body></html>" % self.d["Body"]).encode("utf-8"))

    def m_Close(self, mode=1):
        if int(mode) != 1:
            self.world.violations.append("Close(%s) - only olDiscard is allowed" % mode)


class FakeAttachment(Fake):
    PROPS = ("FileName", "DisplayName", "Type", "Size", "PropertyAccessor", "Index", "Position")
    METHODS = ("SaveAsFile",)
    MAILBOX = True

    def __init__(self, world, data, index):
        super().__init__(world)
        self.a = data
        self.index = index

    def p_FileName(self):
        return self.a["FileName"]

    def p_DisplayName(self):
        return self.a["FileName"]

    def p_Type(self):
        return self.a["Type"]

    def p_Size(self):
        return len(base64.b64decode(self.a["Data"]))

    def p_Index(self):
        return self.index

    def p_Position(self):
        return 0

    def p_PropertyAccessor(self):
        return PropertyAccessor(self.world, {PR_ATTACH_CONTENT_ID: self.a["ContentId"]}, 0)

    def m_SaveAsFile(self, path):
        self.world.op("SaveAsFile " + self.a["FileName"])
        if self.a["FileName"] in self.world.fail_save_attachment:
            raise RuntimeError("Cannot save the attachment (injected)")
        if self.a["Type"] == 4:
            raise RuntimeError("Cannot save a link")
        rp = self.world.real(path)
        with open(rp, "wb") as fh:
            fh.write(base64.b64decode(self.a["Data"]))


class FakeRecipient(Fake):
    PROPS = ("Name", "Address", "Type", "PropertyAccessor")
    MAILBOX = True

    def __init__(self, world, r):
        super().__init__(world)
        self.r = r

    def p_Name(self):
        return self.r[0]

    def p_Address(self):
        return self.r[1]

    def p_Type(self):
        return self.r[2]

    def p_PropertyAccessor(self):
        return PropertyAccessor(self.world, {PR_SMTP_ADDRESS: self.r[1] if "@" in self.r[1] else ""}, 0)
