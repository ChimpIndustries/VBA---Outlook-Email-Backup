"""Run the project's VBA modules inside LibreOffice Basic (VBA-compatibility mode).

Outlook and Word are not available on a build machine, but the parts of the
code that do not talk to them (the PDF Portfolio writer and the text / date /
file-name helpers) can run unchanged in LibreOffice, which understands VBA
syntax when a module starts with "Option VBASupport 1".

Usage (needs LibreOffice and its Python UNO bridge):

    with LibreOfficeBasic() as lo:
        lo.add_module("PdfPortfolio", vba_source)
        result = lo.call("PdfPortfolio", "SomeFunction", arg1, arg2)
"""

import os
import re
import shutil
import subprocess
import tempfile
import time
import uuid

import uno  # noqa: F401  (provided by LibreOffice's python3-uno package)

LIBRARY = "VbaUnderTest"
MODULE_TEXT = 63 * 1024      # with more characters in a module, LibreOffice garbles some of its texts without a word


def text_size(source: str) -> int:
    """How many characters LibreOffice keeps for a module: every different string, name and
    number once, each with an end mark (a number with its type as well)."""
    kept = set()
    for line in source.replace("\r\n", "\n").split("\n"):
        code = ""
        i = 0
        while i < len(line) and line[i] != "'":
            if line[i] == '"':
                end = i + 1
                while end < len(line) and (line[end] != '"' or line[end + 1:end + 2] == '"'):
                    end += 2 if line[end] == '"' else 1
                kept.add(line[i:end])                 # (with its quote: never the same as a name)
                code += " "
                i = end + 1
            else:
                code += line[i]
                i += 1
        kept.update(re.findall(r"[\w.]+", code.replace(".", " ") if not re.search(r"\d\.\d", code) else code))
    return sum(len(text) + (3 if text[0].isdigit() else 1) for text in kept)


def prepare_vba_source(source: str) -> str:
    """Make VBA source text loadable by LibreOffice Basic.

    * drops any "Attribute VB_..." line (there should be none in the paste file),
    * turns on VBA compatibility,
    * replaces Windows API declarations (#If VBA7 ... #End If) with a stub.
    """
    lines = source.replace("\r\n", "\n").split("\n")
    out = ["Option VBASupport 1"]
    in_cc_block = False
    declared = []
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("Attribute VB_"):
            continue
        if re.match(r"#If\s+VBA7", stripped, re.I):
            in_cc_block = True
            continue
        if in_cc_block:
            m = re.search(r"Declare\s+(?:PtrSafe\s+)?Function\s+(\w+)", stripped, re.I)
            if m and m.group(1) not in declared:
                declared.append(m.group(1))
            if re.match(r"#End\s+If", stripped, re.I):
                in_cc_block = False
                for name in declared:          # Windows API calls cannot run here: stubs return 0
                    out.append(f"Private Function {name}(ParamArray args()) As Long")
                    out.append(f"    {name} = 0")
                    out.append("End Function")
            continue
        out.append(line)
    return "\n".join(out)


class LibreOfficeBasic:
    def __init__(self):
        self.profile = tempfile.mkdtemp(prefix="lo_profile_")
        self.pipe = "vbatest_" + uuid.uuid4().hex[:8]
        self.proc = None
        self.ctx = None

    def __enter__(self):
        self.proc = subprocess.Popen(
            ["soffice", "--headless", "--invisible", "--nologo", "--norestore",
             "--nodefault", f"--accept=pipe,name={self.pipe};urp;",
             "-env:UserInstallation=file://" + self.profile],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local)
        deadline = time.time() + 90
        while True:
            try:
                self.ctx = resolver.resolve(
                    f"uno:pipe,name={self.pipe};urp;StarOffice.ComponentContext")
                break
            except Exception:
                if time.time() > deadline:
                    raise RuntimeError("LibreOffice did not start")
                time.sleep(0.5)
        smgr = self.ctx.ServiceManager
        self.libs = smgr.createInstanceWithContext(
            "com.sun.star.script.ApplicationScriptLibraryContainer", self.ctx)
        if not self.libs.hasByName(LIBRARY):
            self.libs.createLibrary(LIBRARY)
        self.libs.loadLibrary(LIBRARY)
        self.lib = self.libs.getByName(LIBRARY)
        factory = smgr.createInstanceWithContext(
            "com.sun.star.script.provider.MasterScriptProviderFactory", self.ctx)
        self.provider = factory.createScriptProvider("")
        return self

    def add_module(self, name: str, vba_source: str):
        source = prepare_vba_source(vba_source)
        if text_size(source) > MODULE_TEXT:
            raise AssertionError("module %s: %d characters of texts and names are too many for LibreOffice (%d); "
                                 "test it in smaller parts" % (name, text_size(source), MODULE_TEXT))
        if self.lib.hasByName(name):
            self.lib.removeByName(name)
        self.lib.insertByName(name, source)

    def call(self, module: str, function: str, *args):
        script = self.provider.getScript(
            f"vnd.sun.star.script:{LIBRARY}.{module}.{function}"
            "?language=Basic&location=application")
        result = script.invoke(tuple(args), (), ())
        return result[0]

    def __exit__(self, *exc):
        try:
            desktop = self.ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", self.ctx)
            desktop.terminate()
        except Exception:
            pass
        try:
            self.proc.wait(timeout=30)
        except Exception:
            self.proc.kill()
        shutil.rmtree(self.profile, ignore_errors=True)
        return False


def read_module(path: str) -> str:
    with open(path, "rb") as fh:
        data = fh.read()
    return data.decode("ascii")


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    print(prepare_vba_source(read_module(os.path.join(here, "..", "OutlookEmailExtractor-VBA.txt")))[:400])
