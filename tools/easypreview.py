"""一鍵關閉、復原、更新 easyPreview。

    python easypreview.py status    列出開著的視窗
    python easypreview.py close     記下每個視窗的狀態後全部關閉
    python easypreview.py restore   把 close 關掉的視窗開回來
    python easypreview.py update    編譯 → 關閉 → 換成新版 → 復原

狀態存在 Documents\\easyPreview\\session，復原成功後移到 session\\last（只保留最近一次）。
任何一個視窗現在不能關（有對話框、清單還在讀取…）時，整批都不會關閉。
"""
import errno
import glob
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time

import psutil

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PROJECT = os.path.join(ROOT, "easyPreview", "easyPreview.vbproj")
RELEASE = os.path.join(ROOT, "easyPreview", "bin", "Release")
# 測試時可以用環境變數指定另一份 exe；此時只會處理用那份 exe 開的視窗
EXE = os.environ.get("EASYPREVIEW_EXE", os.path.join(RELEASE, "EasyPreview.exe"))
SESSION = os.path.join(os.path.expanduser("~"), "Documents", "easyPreview", "session")
LAST = os.path.join(SESSION, "last")
PIPE = "\\\\.\\pipe\\easyPreview Window "


class Failed(Exception):
    pass


def window_pids():
    result = []
    for p in psutil.process_iter(["name", "exe"]):
        if (p.info["name"] or "").lower() != "easypreview.exe":
            continue
        exe = p.info["exe"]  # 讀不到（以系統管理員執行）時也算，之後會回報無法連線
        if exe is None or os.path.normcase(exe) == os.path.normcase(EXE):
            result.append(p.pid)
    return sorted(result)


def ask(pid, command, timeout=5.0):
    """送一個指令給視窗，回傳狀態"""
    deadline = time.monotonic() + timeout
    while True:
        try:
            with open(PIPE + str(pid), "r+b", buffering=0) as f:
                f.write((command + "\n").encode("utf-8"))
                data = b""
                while not data.endswith(b"\n"):
                    chunk = f.read(65536)
                    if not chunk:
                        break
                    data += chunk
            return json.loads(data.decode("utf-8") or "{}")
        except OSError as e:
            # 不存在：視窗正在重建 pipe；EINVAL：忙碌中。都再試一下
            if not isinstance(e, FileNotFoundError) and e.errno != errno.EINVAL:
                raise Failed(f"視窗 {pid} 無法連線：{e}")
        if time.monotonic() > deadline:
            raise Failed(f"視窗 {pid} 沒有回應")
        time.sleep(0.05)


def pending():
    """還沒復原的狀態檔；持有語音指令的視窗排最後，開啟後就會是最後啟用的"""
    files = glob.glob(os.path.join(SESSION, "*.json"))
    return sorted(files, key=lambda f: (load(f)["Remote"], f))


def load(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def describe(state):
    name = os.path.basename(state["Path"]) or "（未命名）"
    selected = state["Selected"][0] + 1 if state["Selected"] else "-"
    return f"{name}　{selected} / {len(state['Items'])}"


def status():
    pids = window_pids()
    for pid in pids:
        try:
            s = ask(pid, "status")
            print(f"  {pid:<7}{s['title']}　{s['index'] + 1} / {s['count']}　{'' if 'restoring' in s else '（舊版，不支援復原）'}")
        except Failed as e:
            print(f"  {e}")
    print(f"{len(pids)} 個視窗開著，{len(pending())} 個等待復原")


def close():
    pids = window_pids()
    problems = []
    for pid in pids:
        try:
            s = ask(pid, "canclose")
            if "restoring" not in s:
                problems.append(f"{pid}（{s.get('title')}）是舊版，不支援復原")
            elif s["message"] != "ok":
                problems.append(f"{pid}（{s['title']}）{s['message']}")
        except Failed as e:
            problems.append(str(e))
    if problems:
        raise Failed("沒有關閉任何視窗：\n  " + "\n  ".join(problems))

    for pid in pids:
        process = psutil.Process(pid)
        s = ask(pid, "suspend", timeout=15)
        if s["message"] != "ok":
            raise Failed(f"{pid}（{s['title']}）{s['message']}；已經關閉的可以用 restore 開回來")
        try:
            process.wait(timeout=20)
        except psutil.TimeoutExpired:
            raise Failed(f"{pid}（{s['title']}）已記錄狀態但沒有關閉；已經關閉的可以用 restore 開回來")
        if not glob.glob(os.path.join(SESSION, f"*_{pid}.json")):
            raise Failed(f"{s['title']} 關閉了，但在 {SESSION} 找不到它的狀態檔；其他視窗沒有關閉")
        print(f"已關閉：{s['title']}")
    print(f"共關閉 {len(pids)} 個視窗")


def restore():
    files = pending()
    if not files:
        print("沒有需要復原的視窗")
        return
    if not os.path.isfile(EXE):
        raise Failed(f"找不到 {EXE}")
    shutil.rmtree(LAST, ignore_errors=True)
    os.makedirs(LAST)
    failed = 0
    for path in files:
        state = load(path)
        before = set(window_pids())
        # startfile：由檔案總管的機制啟動，這支程式結束後視窗仍會留著
        os.startfile(EXE, "open", f'--restore "{path}"', os.path.dirname(EXE))
        result = wait_restored(os.path.basename(path), before)
        if result is None:
            failed += 1
            print(f"復原失敗：{describe(state)}（狀態檔保留在 {path}）")
            continue
        if result["restoreError"]:
            # 視窗已經開著，再開一次只會重複，所以狀態檔照樣移到 last
            print(f"只復原了一部分：{describe(state)}　{result['restoreError']}")
        else:
            print(f"已復原：{describe(state)}")
        os.replace(path, os.path.join(LAST, os.path.basename(path)))
    if failed:
        raise Failed(f"{failed} 個視窗沒有復原，可以再執行一次 restore")
    print(f"共復原 {len(files)} 個視窗")


def wait_restored(session, before, timeout=90):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        time.sleep(0.5)
        for pid in set(window_pids()) - before:
            try:
                s = ask(pid, "status", timeout=1)
            except Failed:
                continue  # 還在啟動
            if s.get("session") == session and not s["restoring"]:
                return s
    return None


def build(out_dir=None):
    tools = sorted(glob.glob(r"C:\Program Files\Microsoft Visual Studio\*\*\MSBuild\Current\Bin\MSBuild.exe"))
    if not tools:
        raise Failed("找不到 MSBuild")
    cmd = [tools[-1], PROJECT, "/p:Configuration=Release", "/v:q", "/nologo", "/clp:ErrorsOnly"]
    if out_dir:
        cmd.append(f"/p:OutDir={out_dir}\\")
    if subprocess.run(cmd).returncode:
        raise Failed("編譯失敗")


def update():
    print("編譯中…")
    # 先編譯到別的資料夾：有錯誤時開著的視窗完全不受影響
    build(os.path.join(tempfile.gettempdir(), "easyPreview_build"))
    old = EXE + ".old"
    close()
    try:
        if os.path.isfile(EXE):
            shutil.copy2(EXE, old)
        try:
            build()
        except Failed:
            if os.path.isfile(old):
                shutil.copy2(old, EXE)
            print("無法換成新版，已還原舊版")
            raise
        print("已換成新版")
    finally:
        restore()


if __name__ == "__main__":
    actions = {"status": status, "close": close, "restore": restore, "update": update}
    if len(sys.argv) != 2 or sys.argv[1] not in actions:
        sys.exit(__doc__)
    try:
        actions[sys.argv[1]]()
    except Failed as e:
        sys.exit(str(e))
