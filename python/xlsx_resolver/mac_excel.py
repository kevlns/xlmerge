# Copyright © 2026 Vant <sl_kevln@163.com>
"""Calculate a temporary, macro-free workbook in one private Excel process."""
import os
import plistlib
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties


def recalculate(source, result, timeout, checkpoint):
    bundle = Path(os.environ.get("XLMERGE_EXCEL_APP", "/Applications/Microsoft Excel.app"))
    with (bundle / "Contents/Info.plist").open("rb") as stream:
        info = plistlib.load(stream)
    if info.get("CFBundleIdentifier") != "com.microsoft.Excel":
        raise RuntimeError("Selected application is not Microsoft Excel")
    binary = bundle / "Contents/MacOS" / "Microsoft Excel"
    with tempfile.TemporaryDirectory(prefix="xlmerge-mac-excel-") as temp:
        # Only the calculation copy is reserialized. In particular it has no VBA,
        # external workbook links or prior formula caches.
        working = Path(temp) / "Calculation.xlsx"
        model = load_workbook(source, keep_vba=False, keep_links=False)
        try:
            model.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)
            model.save(working)
        finally:
            model.close()
        deadline = time.monotonic() + timeout
        with subprocess.Popen([str(binary), "-ApplePersistenceIgnoreState", "YES"],
                              stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                              stderr=subprocess.DEVNULL, start_new_session=True) as excel:
            try:
                # The Apple Events target is the PID returned by our own fork.
                # If Excel forwards the launch to another instance, fail closed.
                with subprocess.Popen([sys.executable, __file__, str(excel.pid), str(working)],
                                      stdout=subprocess.DEVNULL, stderr=subprocess.PIPE,
                                      text=True) as driver:
                    try:
                        while True:
                            checkpoint()
                            if excel.poll() is not None:
                                raise RuntimeError("The dedicated Excel instance exited")
                            remaining = deadline - time.monotonic()
                            if remaining <= 0:
                                raise RuntimeError("Timed out waiting for the dedicated Excel instance")
                            try:
                                _, error = driver.communicate(timeout=min(.25, remaining))
                                break
                            except subprocess.TimeoutExpired:
                                continue
                        if driver.returncode:
                            raise RuntimeError(error.strip()[-1500:])
                    finally:
                        if driver.poll() is None:
                            driver.kill()
                shutil.copyfile(working, result)
            finally:
                if excel.poll() is None:
                    excel.terminate()
                    try:
                        excel.wait(timeout=3)
                    except subprocess.TimeoutExpired:
                        excel.kill()


def drive(pid, working):
    from appscript import app, k
    # Readiness may lag behind fork. Only retry the read-only probe.
    deadline = time.monotonic() + 15
    while True:
        try:
            excel = app(pid=pid)
            excel.version.get(timeout=2)
            break
        except Exception:
            if time.monotonic() >= deadline:
                raise
            time.sleep(.25)
    excel.open_workbook(workbook_file_name=str(working), update_links=k.do_not_update_links,
                        read_only=False, add_to_mru=False)
    book = excel.workbooks[working.name]
    excel.calculate()
    book.save()
    book.close(saving=k.no)


if __name__ == "__main__":
    drive(int(sys.argv[1]), Path(sys.argv[2]))
