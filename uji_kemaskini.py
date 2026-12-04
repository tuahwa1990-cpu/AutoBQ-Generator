"""Ujian Windows: jalankan skrip kemaskini semasa exe lama masih hidup, kemudian pastikan tetingkap baharu muncul."""
import os
import shutil
import subprocess
import sys
import tempfile
import time

import bq_core as core

folder = tempfile.mkdtemp()
current = os.path.join(folder, "AutoBQ_Generator.exe")
new = current + ".new"
shutil.copy(sys.argv[1], current)
shutil.copy(sys.argv[1], new)


def titles():
    cmd = "Get-Process AutoBQ_Generator -ErrorAction SilentlyContinue | ForEach-Object { $_.MainWindowTitle }"
    return subprocess.run(["powershell", "-NoProfile", "-Command", cmd], capture_output=True, text=True).stdout


def kill():
    subprocess.run(["taskkill", "/F", "/IM", "AutoBQ_Generator.exe"], capture_output=True)


def wait_window():
    for _ in range(60):
        if "Auto BQ Generator" in titles():
            return True
        time.sleep(1)
    return False


subprocess.Popen([current])
assert wait_window(), "App lama tidak hidup: " + titles()
bat = os.path.join(folder, "update_autobq.bat")
with open(bat, "w", encoding="mbcs") as f:
    f.write(core.update_script(current, new))
subprocess.Popen(["cmd", "/c", bat], creationflags=0x08000000)
time.sleep(5)
assert os.path.exists(new), "Exe diganti sebelum app lama ditutup"
kill()
ok = wait_window()
time.sleep(3)
result = titles()
kill()
assert ok and "Error" not in result, "Gagal hidup semula: " + result
assert not os.path.exists(new), "Exe tidak diganti"
print("Kemaskini dan hidup semula: LULUS")
