# -*- coding: utf-8 -*-
"""
cu_client.py —— 桌面控制的常驻通道

背景：
    旧实现每次操作都新起一个 powershell.exe，671 城扫描会产生数千次进程启动：
      * 每城约 11 次调用 → 窗口闪一下，用户看到"一直跳黑窗口"
      * 每次都要重新 Add-Type 编译 C#，单城额外开销接近 1 秒
    本模块改为「一个常驻 PowerShell 服务 + 逐行 JSON 协议」：
      * 全程只启动 1 次进程，窗口用 CREATE_NO_WINDOW + SW_HIDE 彻底隐藏
      * 请求用 ensure_ascii=True 发送，中文城市名转成 \\uXXXX，不依赖控制台代码页
      * 出错只返回错误行，进程继续存活；通讯异常才重启一次
      * 若常驻通道彻底不可用，自动降级为原来的一次性调用，保证功能不中断
"""
import json
import os
import queue
import subprocess
import threading
import time

CREATE_NO_WINDOW = 0x08000000
SERVER_SCRIPT = "cu_server.ps1"

_global_lock = threading.Lock()
_client = None


def default_powershell():
    return os.path.join(
        os.environ.get("SystemRoot", r"C:\Windows"),
        "System32", "WindowsPowerShell", "v1.0", "powershell.exe",
    )


class Client(object):
    def __init__(self, script_dir, powershell=None, call_timeout=40.0):
        script_dir = os.path.abspath(script_dir)
        self.script = os.path.join(script_dir, SERVER_SCRIPT)
        self.legacy_script = os.path.join(script_dir, "computer_use.ps1")
        self.powershell = powershell or default_powershell()
        self.call_timeout = float(call_timeout)
        self.proc = None
        self.q = None
        self.err_q = None
        self.ready = False
        self.legacy = False
        self.restarts = 0
        self.lock = threading.Lock()

    # ---------------- 进程管理 ----------------
    def _startupinfo(self):
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0  # SW_HIDE
        return si

    def _spawn(self):
        self._kill()
        self.q = queue.Queue()
        self.err_q = queue.Queue()
        self.proc = subprocess.Popen(
            [self.powershell, "-NoProfile", "-Sta", "-ExecutionPolicy", "Bypass",
             "-File", self.script],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True, encoding="utf-8", errors="replace",
            bufsize=1,
            cwd=os.path.dirname(self.script),
            creationflags=CREATE_NO_WINDOW,
            startupinfo=self._startupinfo(),
        )
        threading.Thread(target=self._pump, args=(self.proc.stdout, self.q), daemon=True).start()
        threading.Thread(target=self._pump, args=(self.proc.stderr, self.err_q), daemon=True).start()
        # 握手：等待 {"ready":true}，丢弃启动阶段可能混入的其他输出
        self.ready = False
        deadline = time.time() + 30
        while time.time() < deadline:
            try:
                line = self.q.get(timeout=2)
            except queue.Empty:
                break
            line = (line or "").strip()
            if not line:
                continue
            try:
                data = json.loads(line)
            except Exception:
                continue
            if data.get("ready"):
                self.ready = True
                break
        return self.ready

    @staticmethod
    def _pump(stream, q):
        try:
            for line in stream:
                q.put(line)
        except Exception:
            pass

    def _kill(self):
        if self.proc is not None:
            try:
                if self.proc.stdin:
                    self.proc.stdin.close()
            except Exception:
                pass
            try:
                self.proc.terminate()
                self.proc.wait(timeout=3)
            except Exception:
                try:
                    self.proc.kill()
                except Exception:
                    pass
        self.proc = None
        self.ready = False

    def close(self):
        with self.lock:
            self._kill()

    # ---------------- 请求 ----------------
    def _legacy_call(self, op, payload):
        """降级路径：原来的一次性进程调用（同样隐藏窗口）。"""
        proc = subprocess.run(
            [self.powershell, "-NoProfile", "-ExecutionPolicy", "Bypass",
             "-File", self.legacy_script, "-Op", op],
            input=json.dumps(payload, ensure_ascii=True),
            text=True, encoding="utf-8", errors="replace", capture_output=True,
            cwd=os.path.dirname(self.legacy_script),
            creationflags=CREATE_NO_WINDOW,
            startupinfo=self._startupinfo(),
        )
        out = (proc.stdout or "").strip()
        if proc.returncode != 0 or not out:
            raise RuntimeError("桌面控制失败 %s: %s" % (op, (proc.stderr or "").strip()[:200]))
        try:
            return json.loads(out.splitlines()[-1])
        except Exception:
            raise RuntimeError("桌面控制返回异常: " + out[:200])

    def call(self, op, payload=None):
        payload = payload or {}
        if self.legacy:
            return self._legacy_call(op, payload)
        with self.lock:
            line = json.dumps({"op": op, "payload": payload}, ensure_ascii=True)
            for attempt in (1, 2):
                if self.proc is None or self.proc.poll() is not None or not self.ready:
                    self.restarts += 1
                    if not self._spawn():
                        if not os.path.exists(self.script):
                            raise RuntimeError("缺少桌面控制脚本：%s" % self.script)
                        break
                try:
                    self.proc.stdin.write(line + "\n")
                    self.proc.stdin.flush()
                except Exception:
                    self._kill()
                    continue
                try:
                    raw = self.q.get(timeout=self.call_timeout)
                except queue.Empty:
                    self._kill()
                    continue
                raw = (raw or "").strip()
                if not raw:
                    continue
                try:
                    data = json.loads(raw)
                except Exception:
                    continue
                if data.get("ok"):
                    return data
                raise RuntimeError(data.get("error") or ("%s 执行失败" % op))
        # 常驻通道不可用 → 永久降级
        self.legacy = True
        return self._legacy_call(op, payload)


def get_client(script_dir, powershell=None):
    """同一目录共用一个常驻进程（扫描与监控不会并发）。"""
    global _client
    with _global_lock:
        if _client is None or os.path.dirname(_client.script) != os.path.abspath(script_dir):
            if _client is not None:
                _client.close()
            _client = Client(script_dir, powershell)
        return _client


def close_client():
    global _client
    with _global_lock:
        if _client is not None:
            _client.close()
            _client = None
