"""Compare spreadsheet, text and presentation host operations with native LibreOffice.

Run with LibreOffice's Python and the path to the matching soffice executable.
Only new, unsaved documents are opened. No macro code or user settings are loaded.
"""
import json
import pathlib
import subprocess
import sys
import tempfile
import time
import uuid

import uno


def compare(desktop):
    results = {}
    hidden = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    hidden.Name = "Hidden"
    hidden.Value = True
    for product in ("scalc", "swriter", "simpress"):
        doc = desktop.loadComponentFromURL("private:factory/" + product, "_blank", 0, (hidden,))
        try:
            if product == "scalc":
                sheet = doc.Sheets.getByIndex(0)
                sheet.getCellByPosition(1, 0).Value = 12
                sheet.getCellRangeByName("A2").String = "Sales"
                results["calc"] = sheet.getCellRangeByName("A1:B2").getDataArray()
            elif product == "swriter":
                doc.Text.String = "A Draft"
                c = doc.Text.createTextCursor()
                c.gotoStart(False)
                c.goRight(2, False)
                c.goRight(5, True)
                c.String = "Report"
                c.gotoEnd(False)
                doc.Text.insertControlCharacter(c, 0, False)
                doc.Text.insertString(c, "Done", False)
                results["writer"] = doc.Text.String
            else:
                pages = doc.DrawPages
                page = pages.getByIndex(0)
                shape = doc.createInstance("com.sun.star.drawing.TextShape")
                page.add(shape)
                shape.String = "Ready"
                results["impress"] = (pages.getCount(), page.getByIndex(page.getCount()-1).getString())
        finally:
            doc.close(True)
    print(json.dumps(results))
    assert results["calc"] == (("", 12.0), ("Sales", ""))
    assert results["writer"].replace("\r\n", "\n") == "A Report\nDone"
    assert results["impress"] == (1, "Ready")


def main():
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    pipe = "pipe,name=office_tests_" + uuid.uuid4().hex + ";urp;"
    with tempfile.TemporaryDirectory() as directory:
        profile = pathlib.Path(directory).resolve().as_uri()
        process = subprocess.Popen(
            [sys.argv[1], "-env:UserInstallation=" + profile, "--headless", "--norestore",
             "--nodefault", "--accept=" + pipe + "StarOffice.ComponentContext"],
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)
        )
        desktop = None
        try:
            for _ in range(120):
                try:
                    ctx = resolver.resolve("uno:" + pipe + "StarOffice.ComponentContext")
                    break
                except Exception:
                    if process.poll() is not None:
                        raise
                    time.sleep(0.25)
            else:
                raise TimeoutError("LibreOffice failed to start")
            desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            compare(desktop)
        finally:
            if desktop is not None:
                desktop.terminate()
            try:
                process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                process.terminate()
                process.wait(timeout=10)


if __name__ == "__main__":
    main()
