# -*- coding: utf-8 -*-
"""雨课堂批阅 Skill 公共工具：浏览器调用、HTML 清洗、JSON 读写。

所有与雨课堂的交互都通过 `agent-browser`（已登录的浏览器会话）完成。
"""
import json
import os
import re
import subprocess
import time
from html.parser import HTMLParser


# ---------------------------------------------------------------- JSON utils
def load_json(path, default=None):
    if not os.path.exists(path):
        return default
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def save_json(path, obj):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=1)


# ------------------------------------------------------------ HTML -> plain text
class _TextExtractor(HTMLParser):
    """把雨课堂富文本/转义代码转成可读纯文本（保留换行，正确还原 < > &）。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts = []
        self.skip = 0

    def handle_starttag(self, tag, attrs):
        if tag == "br":
            self.parts.append("\n")
        elif tag in ("p", "div", "li", "tr", "h1", "h2", "h3", "h4", "pre", "table"):
            if self.parts and not self.parts[-1].endswith("\n"):
                self.parts.append("\n")
        elif tag in ("style", "script"):
            self.skip += 1

    def handle_endtag(self, tag):
        if tag in ("p", "div", "li", "tr", "h1", "h2", "h3", "h4", "pre", "table"):
            if self.parts and not self.parts[-1].endswith("\n"):
                self.parts.append("\n")
        elif tag in ("style", "script") and self.skip:
            self.skip -= 1

    def handle_data(self, data):
        if not self.skip:
            self.parts.append(data)


def html_to_text(s):
    """雨课堂的 words/Body 字段：外层是 HTML，代码里的 < > 已转成 &lt; &gt;。
    必须让 HTMLParser 同时处理标签与实体，否则 C++ 的 #include<iostream> 会被当标签吃掉。
    """
    if not s:
        return ""
    p = _TextExtractor()
    p.feed(s)
    p.close()
    t = "".join(p.parts).replace("\xa0", " ")
    t = re.sub(r"[ \t]+\n", "\n", t)
    t = re.sub(r"\n{3,}", "\n\n", t)
    return t.strip()


# --------------------------------------------------------------- browser bridge
DEFAULT_HOME = "https://changjiang.yuketang.cn/subject?type=7&classroom={classroom}&exam_id={exam}&university_id={university}"


class Browser:
    """通过 agent-browser CLI 驱动已登录的浏览器会话（默认 yuketang-grade）。"""

    def __init__(self, session="yuketang-grade"):
        self.session = session

    def run(self, args, timeout=240):
        env = os.environ.copy()
        env["AGENT_BROWSER_SESSION"] = self.session
        p = subprocess.run(["agent-browser"] + args, capture_output=True, text=True, env=env, timeout=timeout)
        if p.returncode != 0 and not p.stdout.strip():
            raise RuntimeError(f"agent-browser {' '.join(args[:2])} failed: {p.stderr.strip()[:400]}")
        return p.stdout.strip()

    def eval_js(self, js):
        """执行 JS。agent-browser 把返回值按 JSON 输出，这里解码一次。"""
        out = self.run(["eval", js])
        try:
            return json.loads(out)
        except Exception:
            return out

    def eval_json(self, js):
        """JS 里 return JSON.stringify(obj) 时用：解码两次得到 dict/list。"""
        out = self.eval_js(js)
        if isinstance(out, str):
            return json.loads(out)
        return out

    def open(self, url, timeout=120):
        return self.run(["open", url], timeout=timeout)

    def url(self):
        return self.eval_js("location.href")

    def ensure_host(self, home, host="changjiang.yuketang.cn"):
        """保证当前页面位于雨课堂主域（相对路径 fetch 才能工作），否则导航到 home。"""
        try:
            cur = self.url() or ""
        except Exception:
            cur = ""
        if host not in cur:
            self.open(home)
            time.sleep(1.0)

    def fetch_text(self, path):
        js = "fetch(%s).then(r=>r.text())" % json.dumps(path)
        return self.eval_js(js)

    def fetch_json(self, path):
        txt = self.fetch_text(path)
        if isinstance(txt, (dict, list)):
            return txt
        return json.loads(txt)


def cb():
    """cache buster"""
    return str(int(time.time() * 1000))
