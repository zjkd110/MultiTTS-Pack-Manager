# -*- coding: utf-8 -*-
"""
MultiTTS / BDeTTS 离线语音包管理器（Windows 桌面版）v3.32

真实包结构（MultiTTS 体系）：
    config.yaml                         引擎 → Speaker 列表（code / name / desc / avatar / gender / speed / volume）
    <引擎>/avatar/<图片>                 音色头像
    <引擎>/<实例ID>/acoustic/<code>.*    音色模型（.voc.dat / .bin / .jet 等）
    <引擎>/<厂商>/<code>_streaming/*     字节跳动样式的模型目录
    <引擎>/<code>/*                      微软样式的模型目录
    engines.yaml                         引擎声明（name 就是 App 顶部页签文字）

功能：
 1. 扫描 config.yaml 列出全部音色：引擎、ID(code)、名称、描述、头像、模型占用
 2. 头像缩略图 + 大图预览
 3. 编辑 引擎 / 标签名 / 名称 / 描述 / ID(code) / 性别 / 语速 / 音量 / 音调 / 采样率，只改对应行；语速/音调为带常用值的下拉框，也可直接输入自定义值
 4. 更换头像，写回 <引擎>/avatar/ 并同步 avatar 字段
 5. 无配置条目的模型文件也能列出，编辑时自动补一条 Speaker 配置
 6. 删除 / 仅保留 / 提取单音色，配置文件与模型、头像一起处理
 7. 首次改动自动备份 .bak，可一键恢复;备注名存在包旁 .names.json
 8. 体检 / 修复“导不进 MultiTTS”的包；标签页名称（engines.yaml 的 name）可改名
 9. config 只有占位（如一行 bdetts:）、音色全在 sougou/acoustic 里时，一键按模型补出音色并登记引擎
 10. 自动补描述：按音色名称里的特征词补“成熟大叔 / 清朗男声 / 文艺少年”这类描述，只填空的
 11. 按试听补描述：给每个音色一段 wav，量基频和语速，再按测量值出描述（不靠名字猜）
 12. 导出/提取时按性别 + 年龄感补头像（从有头像的语音包里攒素材库）
 13. 列表检索：关键字 + 引擎 / 性别 / 头像 / 缺模型筛选，点表头排序
 14. 批量改音色信息：勾选多条一次改名称/描述/性别/类型/语言/语速/音量/音调/采样率；名称和描述都支持前加、后加、替换
 15. 素材库头像墙：缩略图筛选、黑名单、把选中头像一次配给多条音色
 16. 重复代号一键修：保留第一个，其余改 code_2/3，模型头像一起改名
 17. 清理缺模型音色：另存新包时删掉没有模型文件的配置条目
 18. 合并多个包：按引擎代码合并 config/engines；同引擎同代号自动加 _2/_3，头像和模型跟着改名；选包/预览/保存用第 1/2/3 步标注，窗口记住上次目录
 19. 备份管理：列出 .bak / .bak.时间戳，可恢复或删除
 20. 导出清单 CSV：按当前筛选结果导出，Excel 直接打开
 21. 编辑音色时保存前可先看字段 diff，再决定写不写
 22. 本地配置：输出目录、头像素材库、导出补头像开关、上次合并目录存进 settings.json，下次启动自动读回
 22. 名称库：内置/外部《中文TTS发音人名称库.txt》，按平台+代号/拼音把 XiaoXiao 这类拼音名自动显示成中文；可单条或批量改 config，歧义不硬猜

命令行：
    py -3 multitts_pack_manager.py --selftest
    py -3 multitts_pack_manager.py --uitest 包.zip
"""

import io
import json
import os
import re
import sys
import base64
import math
import queue
import shutil
import threading
import time
import zipfile

from tts_name_lib import (NAME_LIB, NAME_LIB_PATH, clean_description, is_placeholder,
                          platform_from_engine)

try:
    from PIL import Image
except Exception:  # pragma: no cover
    Image = None

APP_TITLE = "语音包管理器"
APP_VERSION = "v3.32"
DEFAULT_AVATAR_ROOT = r"E:\驱动备份\离线语音"
# 编辑/批量改字段里语速、音调的常用值；选择框仍可直接输入自定义数值
SPEED_PRESETS = ("0.5", "0.8", "0.9", "1.0", "1.1", "1.2", "1.5", "1.8", "2.0", "2.5", "3.0")
PITCH_PRESETS = ("0.8", "0.9", "1.0", "1.1", "1.2", "1.5", "2.0")


def platform_for_item(it):
    """识别单个音色所属平台；豆包 BDeTTS 离线包不能按引擎误判成百度。"""
    engine = (it.get("engine") or "").strip()
    label = it.get("engine_label") or ""
    plat = platform_from_engine(engine, label)
    hint = " ".join(str(it.get(k) or "") for k in ("pack", "pack_name", "path"))
    if engine.casefold() in ("bdetts", "bdtts") and (
            "豆包" in (hint + " " + label) or "doubao" in (hint + " " + label).casefold()):
        return "豆包"
    return plat


def name_without_meta(value):
    """去掉豆包/剪映音色名后面附带的「女 | 青年 | 温柔」等标签。"""
    s = str(value or "").strip().strip(",，")
    s = re.split(r"\s+[男女]\s*\|", s, maxsplit=1)[0]
    return s.strip().strip(",，")


def apply_text_mode(old, mode, text):
    """按「不改 / 前面加 / 后面加 / 替换为」生成新文本；不改时原样返回。"""
    old = str(old or "")
    text = str(text or "")
    if mode == "前面加":
        return text + old
    if mode == "后面加":
        return old + text
    if mode == "替换为":
        return text
    return old


def shorten_path(p, limit=42):
    """把长路径缩成「盘符\…\末两级」，保证输出目录一行的按钮不被挤出窗口。"""
    p = os.path.normpath(str(p or ""))
    if len(p) <= limit:
        return p
    drive, tail = os.path.splitdrive(p)
    parts = [x for x in tail.replace("/", os.sep).split(os.sep) if x]
    short = (drive + os.sep if drive else "") + "…" + os.sep + os.sep.join(parts[-2:])
    if len(short) > limit:
        short = "…" + os.sep + os.sep.join(parts[-2:])
    if len(short) > limit:
        short = short[:max(1, limit - 1)] + "…"
    return short


def settings_path():
    """本地配置文件路径；可用环境变量 MULTITTS_SETTINGS 覆盖（便于便携/测试）。"""
    override = (os.environ.get("MULTITTS_SETTINGS") or "").strip()
    if override:
        return os.path.abspath(os.path.expanduser(override))
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "MultiTTS语音包管理器", "settings.json")


def load_settings(path=None):
    """读取本地配置；不存在或损坏时回退默认值，返回 (配置, 错误说明)。"""
    p = path or settings_path()
    data = {"version": 1, "output_dir": "", "avatar_root": DEFAULT_AVATAR_ROOT,
            "auto_avatar": True, "merge_dir": "", "keep_selected_on_search": True}
    try:
        with open(p, "r", encoding="utf-8-sig") as fh:
            raw = json.load(fh)
    except FileNotFoundError:
        return data, ""
    except Exception as e:
        return data, "配置文件读取失败：%s" % e
    if not isinstance(raw, dict):
        return data, "配置文件格式不对（顶层不是对象），已用默认值"
    out = raw.get("output_dir")
    if isinstance(out, str):
        data["output_dir"] = out.strip()
    root = raw.get("avatar_root")
    if isinstance(root, str) and root.strip():
        data["avatar_root"] = root.strip()
    auto = raw.get("auto_avatar")
    if isinstance(auto, bool):
        data["auto_avatar"] = auto
    keep_sel = raw.get("keep_selected_on_search")
    if isinstance(keep_sel, bool):
        data["keep_selected_on_search"] = keep_sel
    merge_dir = raw.get("merge_dir")
    if isinstance(merge_dir, str):
        data["merge_dir"] = merge_dir.strip()
    return data, ""


def save_settings(data, path=None):
    """原子写入本地配置，返回配置文件路径。"""
    p = path or settings_path()
    parent = os.path.dirname(p)
    if parent:
        os.makedirs(parent, exist_ok=True)
    payload = {
        "version": 1,
        "output_dir": str(data.get("output_dir") or "").strip(),
        "avatar_root": str(data.get("avatar_root") or DEFAULT_AVATAR_ROOT).strip(),
        "auto_avatar": bool(data.get("auto_avatar", True)),
        "merge_dir": str(data.get("merge_dir") or "").strip(),
        "keep_selected_on_search": bool(data.get("keep_selected_on_search", True)),
    }
    tmp = p + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
            fh.write("\n")
        os.replace(tmp, p)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    return p


def merge_start_dir(state):
    """合并窗口的起始目录：上次合并目录 > 输出目录 > 当前包目录 > 当前目录。"""
    for key in ("merge_dir", "outdir"):
        d = str((state or {}).get(key) or "").strip()
        if d and os.path.isdir(d):
            return d
    p = str((state or {}).get("path") or "").strip()
    if p:
        d = os.path.dirname(os.path.abspath(p))
        if os.path.isdir(d):
            return d
    return os.getcwd()


VOICE_MAP = {
    "bv001": "通用女声", "bv002": "通用男声", "bv004": "开朗青年", "bv009": "知性女生",
    "bv013": "温柔女声", "bv021": "亲切女声", "bv061": "天才童声", "bv064": "小萝莉",
    "bv102": "儒雅青年", "bv107": "霸气青叔", "bv112": "沉稳男声", "bv123": "阳光青年",
    "bv405": "甜美小源", "bv406": "梓梓", "bv407": "燃燃", "bv426": "懒小羊",
}

VOICE_ROOT_NAMES = ("voices", "voice", "speaker", "speakers")
BV_RE = re.compile(r"^bv\d+$", re.IGNORECASE)
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".ico")
ICON_PRIORITY = ("icon.png", "avatar.png", "cover.png", "head.png",
                 "icon.jpg", "avatar.jpg", "cover.jpg",
                 "icon.jpeg", "avatar.jpeg", "icon.gif", "avatar.gif", "icon.webp")
MODEL_SUFFIXES = (".voc", ".dat", ".bin", ".jet", ".model", ".onnx", ".pth", ".pt", ".raw")
NONVOICE_STEMS = {"licence", "license", "text", "common", "dict", "engdict", "engines",
                  "config", "pinyin", "symbols", "g2p", "frontend", "avatar", "readme"}

# 能给「只有模型、config 是占位」的包补配置的引擎，以及它们在 App 里的页签名
AUTOFILL_ENGINES = {"sougou": "搜狗离线", "bdetts": "百度离线"}
AUTOFILL_RATE = {"sougou": "16000", "bdetts": "24000"}
# 搜狗官方音色表（取自 MultiTTS 自带配置）：code -> (名称, 描述, 性别, 语速, 音量, 头像文件)
SOUGOU_PRESETS = {
    "amupro": ("阿牧", "成熟大叔", "1", "1.0", "2.0", "hunhouman.png"),
    "xm2": ("熙木", "清朗男声", "1", "1.0", "1.0", "qinglangman.png"),
    "qingfeng": ("青峰", "磁性男声", "1", "1.0", "1.0", "biaozhunman.png"),
    "yunlong": ("云龙", "阳光男声", "1", "0.5", "3.0", None),
    "kangge": ("康哥", "率性男声", "1", "0.5", "3.0", None),
    "guishu": ("诡叔", "深沉大叔", "1", "1.0", "3.0", None),
    "ruize": ("瑞泽", "温和男声", "1", "0.5", "3.0", None),
    "lvxiaoran": ("旅小然", "文艺少年", "1", "0.5", "3.0", None),
    "taotao": ("淘淘", "邻家小弟", "1", "1.0", "3.0", None),
    "xiyue": ("夕月", "高冷御姐", "0", "1.0", "1.0", "shunvwoman.png"),
    "yaxinpro": ("雅欣", "温柔淑女", "0", "0.7", "1.0", "yujiewoman.png"),
    "yunlan": ("云岚", "情感女声", "0", "0.5", "3.0", None),
    "linglan": ("铃兰", "成熟稳重", "0", "0.5", "3.0", None),
    "shixiaoman": ("史小曼", "历史纪录", "0", "0.5", "3.0", None),
    "lvxiaobing": ("旅小冰", "软萌萝莉", "0", "1.0", "3.0", None),
    "jialin": ("嘉林", "清爽男声", "1", "1.0", "3.0", None),
    "dongbeif": ("东北女声", "东北话", "0", "1.5", "1.0", "dongbeiwoman.png"),
}

# 讯飞离线 msctts 的常用发音人表。官方的 .jet 资源只带模型、没有中文名，
# 纯模型包的 config 往往只有一行 bdetts:，所以这里按资源文件名补一个可读名称。
# 名称以讯飞离线发音人列表为主；个别第三方音色按文件名常用叫法，界面里可随时改。
MSCTTS_PRESETS = {
    "dahuilang": ("大灰狼", "儿童故事", "1"),
    "xiaoai_novel": ("小艾（小说）", "小说女声", "0"),
    "xiaobin": ("小彬", "青年男声", "1"),
    "xiaofang": ("芳芳", "女童声", "0"),
    "xiaofeng": ("小峰", "青年男声", "1"),
    "xiaohou": ("逍遥子", "青年男声", "1"),
    "xiaopei": ("小佩", "青年女声", "0"),
    "xiaoquan": ("小泉", "青年男声", "1"),
    "xiaowei": ("小薇", "青年女声", "0"),
    "xiaoxi": ("小溪", "青年男声", "1"),
    "xiaoxue": ("小雪", "青年女声", "0"),
    "xiaoyan": ("小燕", "青年女声", "0"),
    "xiaoyuan": ("小媛", "中英文女声", "0"),
    "xiaozhang": ("小张", "青年男声", "1"),
    "yifei": ("一菲", "青年女声", "0"),
    "yiping": ("一萍", "青年女声", "0"),
    "yuanye": ("原野", "青年男声", "1"),
}


# 按音色名称推断描述（不是听音频，只认名字里已有的特征词），顺序从具体到宽泛
DESC_RULES = (
    (("御姐", "高冷"), "高冷御姐", "高冷男声"),
    (("萝莉", "软萌", "可爱"), "软萌萝莉", "软萌少年"),
    (("淑女", "温柔", "柔和", "温婉"), "温柔淑女", "温柔男声"),
    (("儒雅", "书卷", "学者"), "儒雅女声", "儒雅大叔"),
    (("甜美", "甜"), "甜美女声", "甜美男声"),
    (("成熟", "大叔", "醇厚", "浑厚", "沧桑"), "成熟女声", "成熟大叔"),
    (("开朗", "阳光", "活力", "青春"), "开朗女声", "开朗青年"),
    (("清朗", "清亮", "清澈", "清爽"), "清朗女声", "清朗男声"),
    (("磁性", "低沉", "厚重", "沉稳", "深沉"), "磁性女声", "磁性男声"),
    (("文艺", "少年"), "文艺少女", "文艺少年"),
    (("情感", "治愈", "温暖", "知性"), "情感女声", "情感男声"),
    (("武侠", "江湖", "侠"), "武侠女声", "武侠男声"),
    (("新闻", "播报", "播音", "资讯"), "新闻播报女声", "新闻播报男声"),
    (("小说", "旁白", "故事", "叙述"), "小说旁白女声", "小说旁白男声"),
    (("邻家",), "邻家妹妹", "邻家少年"),
    (("活泼", "俏皮", "灵动"), "活泼女声", "活泼男声"),
    (("优雅", "端庄"), "优雅女声", "优雅男声"),
    (("霸气", "威严"), "霸气女声", "霸气男声"),
)
FEMALE_HINTS = ("女", "妹", "姐", "妈", "婆", "妮", "娜", "娘", "嫂", "姑", "姨")
DESC_SUFFIXES = ("女声", "男声", "大叔", "少年", "青年", "少女", "御姐", "萝莉",
                 "妹妹", "姐姐", "播报", "旁白", "老爷爷", "阿姨")
SPEAKER_TAG_RE = re.compile(r"!!\S*?speaker\.Speaker", re.IGNORECASE)
SPEAKER_FIELDS = ("code", "name", "desc", "avatar", "gender", "speed", "volume",
                  "sampleRate", "type", "note", "pitch", "locale", "extendUI", "param")


def human_size(num):
    num = float(num)
    for unit in ("B", "KB", "MB", "GB"):
        if num < 1024 or unit == "GB":
            return ("%d %s" % (num, unit)) if unit == "B" else ("%.1f %s" % (num, unit))
        num /= 1024.0
    return "%.1f GB" % num


def fit_dialog(dlg, width, height, parent=None, pad_x=48, pad_y=90):
    """把对话框限制在屏幕内并居中；小屏幕（1366x768/1024x768）不被标题栏切掉。"""
    dlg.update_idletasks()
    sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
    w = max(360, min(int(width), sw - pad_x))
    h = max(260, min(int(height), sh - pad_y))
    x, y = (sw - w) // 2, max(0, (sh - h) // 2 - 16)
    if parent is not None:
        try:
            px, py = parent.winfo_rootx(), parent.winfo_rooty()
            pw, ph = parent.winfo_width(), parent.winfo_height()
            x = px + max(0, (pw - w) // 2)
            y = py + max(0, (ph - h) // 3)
        except Exception:
            pass
    x = max(0, min(x, sw - w))
    y = max(0, min(y, sh - h))
    dlg.geometry("%dx%d+%d+%d" % (w, h, x, y))


def safe_close_dialog(win):
    """先撤焦点/释放 grab/withdraw，再 destroy。

    Tk 9.0.x 在 Windows 上偶尔会在销毁仍持有焦点的 Entry/Combobox 对话框时
    于 tcl9tk90.dll 里 0xc0000005 崩溃（改标签名点确认后闪退）。先让主窗口
    接回焦点并撤下对话框，能稳定规避这一原生崩溃。
    """
    parent = getattr(win, "master", None)
    try:
        win.grab_release()
    except Exception:
        pass
    try:
        win.withdraw()
    except Exception:
        pass
    if parent is not None:
        try:
            parent.focus_force()
        except Exception:
            pass
    try:
        win.update_idletasks()
    except Exception:
        pass
    try:
        win.destroy()
    except Exception:
        pass


# --------------------------------------------------------------------------
# config.yaml 解析与精确改写（逐行，保留其余字节）
# --------------------------------------------------------------------------

def _unquote(value):
    v = value.strip()
    if len(v) >= 2 and v[0] == v[-1] and v[0] in "'\"":
        inner = v[1:-1]
        if v[0] == "'":
            return inner.replace("''", "'")
        return inner.replace('\\"', '"')
    return v


def format_scalar(value, force_quote=False):
    s = str(value)
    if s == "":
        return "''"
    if not force_quote and re.fullmatch(r"-?[0-9]+(\.[0-9]+)?", s):
        return s
    plain_ok = (re.fullmatch(r"[^\s:'\"#\[\]\{\},&*!|>%@`\\][^:'\"#\[\]\{\},&*!|>%@`\\]*", s)
                and s.lower() not in ("null", "true", "false", "yes", "no", "~"))
    if plain_ok and not force_quote:
        return s
    return "'" + s.replace("'", "''") + "'"


def parse_config(text):
    """解析 MultiTTS config.yaml：引擎 → Speaker 块（含每行的行号范围）。"""
    lines = text.splitlines(keepends=True)
    engines = []
    cur = None
    i = 0
    n = len(lines)
    while i < n:
        probe = lines[i].rstrip("\r\n")
        m_eng = re.match(r"^(?:'([^']*)'|\"([^\"]*)\"|([A-Za-z0-9_\-]+)):\s*$", probe)
        if m_eng:
            eng_name = next(x for x in m_eng.groups() if x is not None)
            cur = {"name": eng_name, "key_line": i, "blocks": []}
            engines.append(cur)
            i += 1
            continue
        if cur is not None and re.match(r"^\s*-\s*(!!\S+)?\s*(.*)$", probe):
            start = i
            fields = {}
            m_inline = re.match(r"^\s*-\s*(?:!!\S+\s+)?([A-Za-z0-9_]+)\s*:\s*(.*)$", probe)
            if m_inline and m_inline.group(2).strip():
                fields[m_inline.group(1)] = {"value": _unquote(m_inline.group(2)),
                                             "start": i, "end": i + 1,
                                             "indent": 2, "multi": False}
            j = i + 1
            while j < n:
                p2 = lines[j].rstrip("\r\n")
                if not p2.strip():
                    j += 1
                    continue
                if re.match(r"^\s*-\s", p2):
                    break
                indent = len(p2) - len(p2.lstrip())
                if indent == 0:
                    break
                m2 = re.match(r"^(\s+)([A-Za-z0-9_]+)\s*:\s*(.*)$", p2)
                if not m2:
                    j += 1
                    continue
                key, raw_val, ind = m2.group(2), m2.group(3).strip(), len(m2.group(1))
                if raw_val in ("|", "|-", "|+", ">", ">-", ">+"):
                    k = j + 1
                    while k < n:
                        p3 = lines[k].rstrip("\r\n")
                        if p3.strip() and (len(p3) - len(p3.lstrip())) <= ind:
                            break
                        k += 1
                    fields[key] = {"value": None, "start": j, "end": k, "indent": ind, "multi": True}
                    j = k
                    continue
                fields[key] = {"value": _unquote(raw_val), "start": j, "end": j + 1,
                               "indent": ind, "multi": False}
                j += 1
            cur["blocks"].append({"start": start, "end": j, "fields": fields})
            i = j
            continue
        i += 1
    return {"lines": lines, "engines": engines}


def config_text_of(pack_path):
    """读出包内 config.yaml 文本（优先 UTF-8，兼容 GBK/GB18030）。"""
    with zipfile.ZipFile(pack_path) as z:
        for n in z.namelist():
            if "/" not in n and n.lower() in ("config.yaml", "config.yml"):
                raw = z.read(n)
                try:
                    return n, raw.decode("utf-8-sig")
                except UnicodeDecodeError:
                    return n, raw.decode("gb18030", errors="replace")
    return None, None


def _find_block(parsed, engine, code):
    for eng in parsed["engines"]:
        if eng["name"] != engine:
            continue
        for blk in eng["blocks"]:
            val = blk["fields"].get("code", {}).get("value")
            if val is not None and val.strip() == code:
                return eng, blk
    return None, None


def _apply_config_edits(text, edits, inserts):
    """
    edits: [(start_line, end_line, [new lines])] 按整行替换
    inserts: [(after_line, [lines])] 插到某行之后
    """
    lines = text.splitlines(keepends=True)
    # 从后往前改，避免行号漂移
    for start, end, new_lines in sorted(edits, key=lambda e: e[0], reverse=True):
        lines[start:end] = new_lines
    for after, new_lines in sorted(inserts, key=lambda e: e[0], reverse=True):
        lines[after + 1:after + 1] = new_lines
    return "".join(lines)


def _line_eol(original):
    return "\r\n" if original.endswith("\r\n") else "\n"


def update_speaker_config(text, engine, code, changes):
    """
    修改某个 Speaker 块的字段。changes: {字段: 新值}
    返回 (新文本, 实际改动数)。找不到该音色抛错。
    """
    parsed = parse_config(text)
    eng, blk = _find_block(parsed, engine, code)
    if blk is None:
        raise ValueError("config 里找不到 %s / %s 这个音色" % (engine, code))

    edits = []
    inserts = []
    lines = parsed["lines"]
    changed = 0
    field_indent = 2
    for f in blk["fields"].values():
        field_indent = f.get("indent", 2)
        break

    for field, value in changes.items():
        if value is None:
            continue
        meta = blk["fields"].get(field)
        if meta is None:
            new_line = "%s%s: %s\n" % (" " * field_indent, field, format_scalar(value))
            inserts.append((blk["start"], [new_line]))
            changed += 1
            continue
        if meta.get("multi"):
            # 多行字段整段替换成单行
            eol = _line_eol(lines[meta["start"]])
            new_line = "%s%s: %s%s" % (" " * meta["indent"], field,
                                       format_scalar(value), eol)
            edits.append((meta["start"], meta["end"], [new_line]))
            changed += 1
            continue
        old_raw = lines[meta["start"]]
        # 保留原来的引号风格
        old_val = old_raw.rstrip("\r\n").split(":", 1)[1].strip() if ":" in old_raw else ""
        force_quote = len(old_val) >= 2 and old_val[0] in "'\""
        if old_val in ("''", '""'):
            force_quote = True
        eol = _line_eol(old_raw)
        prefix = old_raw.split(":", 1)[0] + ":"
        new_line = "%s %s%s" % (prefix, format_scalar(value, force_quote), eol)
        edits.append((meta["start"], meta["end"], [new_line]))
        changed += 1

    return _apply_config_edits(text, edits, inserts), changed


def add_speaker_config(text, engine, fields):
    """
    给某个引擎新增一个 Speaker 条目。fields 至少要有 code。
    返回新文本。
    """
    parsed = parse_config(text)
    lines = parsed["lines"]
    eol = "\r\n" if any(l.endswith("\r\n") for l in lines) else "\n"

    block = ["- !!org.nobody.multitts.tts.speaker.Speaker" + eol]
    order = ["avatar", "code", "desc", "extendUI", "gender", "locale", "name",
             "param", "pitch", "sampleRate", "speed", "type", "volume"]
    for key in order:
        if key in fields and fields[key] is not None:
            block.append("  %s: %s%s" % (key, format_scalar(fields[key]), eol))

    target = None
    for eng in parsed["engines"]:
        if eng["name"] == engine:
            target = eng
            break

    edits = []
    inserts = []
    if target is None:
        # 新引擎：加在文件末尾
        if lines and not lines[-1].endswith(("\n", "\r")):
            inserts.append((len(lines) - 1, ["\n"]))
        inserts.append((len(lines) - 1, ["%s:%s" % (engine, eol)] + block))
    else:
        if target["blocks"]:
            last = target["blocks"][-1]
            inserts.append((last["end"] - 1, block))
        else:
            inserts.append((target["key_line"], block))
    return _apply_config_edits(text, edits, inserts)


def remove_speakers_from_text(text, keys):
    """keys: {(engine, code)} 从 config 里删掉这些音色块；空引擎也删掉。"""
    parsed = parse_config(text)
    lines = parsed["lines"]
    ranges = []
    for eng in parsed["engines"]:
        keep_any = False
        removed_all = True
        blocks = eng["blocks"]
        for blk in blocks:
            code = blk["fields"].get("code", {}).get("value")
            if code is None:
                continue
            if (eng["name"], code.strip()) in keys:
                ranges.append((blk["start"], blk["end"]))
                continue
            removed_all = False
        if blocks and removed_all:
            # 引擎块全被删掉时，连引擎键一起删（保持文件干净）
            ranges.append((eng["key_line"], eng["key_line"] + 1))
    for start, end in sorted(ranges, reverse=True):
        lines[start:end] = []
    return "".join(lines)


# --------------------------------------------------------------------------
# 包扫描
# --------------------------------------------------------------------------

def _strip_model_suffix(name):
    stem = name
    changed = True
    while changed:
        changed = False
        low = stem.lower()
        for suf in MODEL_SUFFIXES:
            if low.endswith(suf) and len(stem) > len(suf):
                stem = stem[:-len(suf)]
                changed = True
                break
    return stem


def _is_noise_file(rel):
    """g2p / 授权文件这类附属文件，不能当成一个“音色”列出来。"""
    low = rel.lower()
    parts = low.split("/")
    if any(p in ("g2p", "frontend", "mnc", "zh-cn", "zh-tw", "en-us") for p in parts[:-1]):
        return True
    base = parts[-1]
    if "license" in base or "licence" in base:
        return True
    if base in ("ptl.dat", "ptl.idx", "unified_rule.txt"):
        return True
    return False


def index_models(infos):
    """返回 (models{(engine, stem): [size, files, [条目名]]}, avatars{basename_lower: entry}, engines set)。"""
    models = {}
    avatars = {}
    engines = set()
    for info in infos:
        n = info.filename
        if n.endswith("/"):
            continue
        parts = n.split("/")
        if len(parts) < 2:
            continue
        engine = parts[0]
        low = n.lower()
        if "/avatar/" in low or low.startswith(engine.lower() + "/avatar/"):
            avatars.setdefault(parts[-1].lower(), n)
            continue
        if low.endswith((".yaml", ".yml", ".txt", ".md", ".json", ".ini", ".log")):
            continue
        if low.endswith(IMAGE_EXTS):
            # 引擎图标/封面不是模型，不能当成“只有模型的音色”
            continue
        if _is_noise_file(n):
            continue
        stem = _strip_model_suffix(parts[-1])
        if not stem or stem.lower() in NONVOICE_STEMS or stem.lower().startswith("dict"):
            continue
        key = (engine, stem)
        rec = models.setdefault(key, [0, 0, []])
        rec[0] += info.file_size
        rec[1] += 1
        rec[2].append(n)
        engines.add(engine)
    return models, avatars, engines


def _icon_sort_key(item):
    entry = item["entry"]
    base = entry.rsplit("/", 1)[-1].lower()
    if base in ICON_PRIORITY:
        return (0, ICON_PRIORITY.index(base), entry.count("/"), len(entry))
    return (1, len(ICON_PRIORITY), entry.count("/"), len(entry))


def detect_layout(names):
    """兼容老式 voices/<ID>/ 目录包。"""
    found = {}
    for n in names:
        parts = [p for p in n.split("/") if p]
        for i, p in enumerate(parts[:-1]):
            if p.lower() in VOICE_ROOT_NAMES:
                prefix = "/".join(parts[:i])
                root = (prefix + "/" + p) if prefix else p
                pre = root + "/"
                subs = set()
                for m in names:
                    if m.startswith(pre):
                        rest = m[len(pre):]
                        if rest and "/" in rest:   # 必须是子目录，不能是散落在根下的文件
                            subs.add(rest.split("/")[0])
                if subs:
                    found[root] = subs
    if found:
        root = max(found, key=lambda r: (len(found[r]), -r.count("/"), -len(r)))
        return {"mode": "voices", "root": root, "pre": root + "/", "ids": set(found[root])}

    groups = {}
    for n in names:
        parts = [p for p in n.split("/") if p]
        for i, p in enumerate(parts[:-1]):
            if BV_RE.match(p):
                prefix = "/".join(parts[:i])
                groups.setdefault(prefix, set()).add(p)
    if groups:
        prefix = max(groups, key=lambda k: (len(groups[k]), -len(k)))
        pre = (prefix + "/") if prefix else ""
        return {"mode": "flat", "root": prefix, "pre": pre, "ids": set(groups[prefix])}
    return None


def _clean_val(value):
    v = (value or "").strip()
    return "" if v.lower() in ("null", "~", "none") else v


def guess_locale(code, desc=""):
    """在线音色常常不写 locale，从 code（zh-CN-XiaoxiaoNeural）或 desc（zh-CN, Xiaoxiao）补。"""
    m = re.match(r"^([A-Za-z]{2,3}-[A-Za-z]{2,4})-", code or "")
    if m:
        return m.group(1)
    m = re.match(r"^\s*([A-Za-z]{2,3}-[A-Za-z]{2,4})\b", desc or "")
    if m:
        return m.group(1)
    return ""



def _clean_avatar_name(value):
    return _clean_val(value)


def _avatar_by_stem(avatars):
    out = {}
    for base, entry in avatars.items():
        out.setdefault(os.path.splitext(base)[0].lower(), entry)
    return out


def _uniq_items(items):
    """同引擎同 ID 重复时，给 key 加后缀保证列表唯一（不改实际 code）。"""
    seen = {}
    for it in items:
        k = it["key"]
        if k in seen:
            seen[k] += 1
            it["key"] = "%s\u001f%d" % (k, seen[k])
        else:
            seen[k] = 0
    return items


def _model_preset(ename, stem):
    """纯模型文件没有 config 名称时，按已知引擎的资源文件名补名称/描述/性别。"""
    if (ename or "").lower() == "msctts":
        return MSCTTS_PRESETS.get((stem or "").lower())
    return None


def _models_only_result(cfg_entry, cfg_text, models, avatars, model_engines):
    """config 没有音色条目时：直接按模型文件列音色，编辑时自动补配置。"""
    by_stem = _avatar_by_stem(avatars)
    items = []
    for (ename, stem), v in sorted(models.items()):
        size, files = v[0], v[1]
        av_entry = by_stem.get(stem.lower())
        preset = _model_preset(ename, stem)
        items.append({
            "key": "%s\u001f%s" % (ename, stem),
            "mode": "config", "engine": ename, "code": stem,
            "name": preset[0] if preset else "",
            "desc": preset[1] if preset else "",
            "gender": preset[2] if preset else "",
            "speed": "", "volume": "",
            "locale": "", "type": "", "pitch": "", "sampleRate": "",
            "avatar": av_entry.rsplit("/", 1)[-1] if av_entry else "",
            "avatar_entry": av_entry,
            "size": size, "files": files, "has_speaker": False,
        })
    return {"mode": "config", "items": _uniq_items(items), "cfg_entry": cfg_entry,
            "config_text": cfg_text, "engines": sorted(model_engines),
            "avatar_map": avatars, "icon_count": len(avatars)}


def scan_pack(path):
    """扫描语音包，返回统一结构（mode = config / folder / None）。"""
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
    names = [i.filename for i in infos]
    total_size = sum(i.file_size for i in infos if not i.is_dir())
    try:
        labels = engine_labels(path)
    except Exception:
        labels = {}

    result = {
        "path": path,
        "zip_size": os.path.getsize(path),
        "entry_count": len(infos),
        "total_size": total_size,
        "mode": None,
        "items": [],
        "cfg_entry": None,
        "config_text": None,
        "engines": [],
        "layout": None,
        "top_entries": sorted({n.split("/")[0] for n in names if n.split("/")[0]}),
        "icon_count": 0,
        "avatar_map": {},
        "engine_labels": labels,
    }

    cfg_entry, cfg_text = (None, None)
    try:
        cfg_entry, cfg_text = config_text_of(path)
    except Exception:
        pass

    if cfg_text:
        try:
            parsed = parse_config(cfg_text)
        except Exception:
            parsed = {"lines": [], "engines": []}
        if not any(e["blocks"] for e in parsed["engines"]):
            # config 里没有音色条目：先看是不是老式 voices 目录包，其次按模型文件列
            if detect_layout(names) is None:
                models, avatars, model_engines = index_models(infos)
                if models:
                    result.update(_models_only_result(cfg_entry, cfg_text, models,
                                                      avatars, model_engines))
                    return _attach_engine_labels(result)
        if any(e["blocks"] for e in parsed["engines"]):
            models, avatars, model_engines = index_models(infos)
            by_stem = _avatar_by_stem(avatars)
            items = []
            covered = set()
            engine_order = []
            for eng in parsed["engines"]:
                ename = eng["name"]
                if ename not in engine_order:
                    engine_order.append(ename)
                for blk in eng["blocks"]:
                    code = (blk["fields"].get("code", {}).get("value") or "").strip()
                    if not code:
                        continue
                    covered.add((ename, code.lower()))
                    size, files = 0, 0
                    av = _clean_avatar_name(blk["fields"].get("avatar", {}).get("value") or "")
                    av_entry = None
                    if av:
                        av_entry = avatars.get(av.lower()) or avatars.get(av.rsplit("/", 1)[-1].lower())
                    if not av_entry:
                        av_entry = by_stem.get(code.lower())
                        if av_entry:
                            av = av_entry.rsplit("/", 1)[-1]
                    raw_desc = _clean_val(blk["fields"].get("desc", {}).get("value"))
                    clean_desc = clean_description(raw_desc)
                    clean_locale = _clean_val(blk["fields"].get("locale", {}).get("value"))
                    items.append({
                        "key": "%s\u001f%s" % (ename, code),
                        "mode": "config",
                        "engine": ename,
                        "code": code,
                        "name": _clean_val(blk["fields"].get("name", {}).get("value")),
                        "desc": clean_desc,
                        "desc_was_prefixed": raw_desc != clean_desc,
                        "gender": _clean_val(blk["fields"].get("gender", {}).get("value")),
                        "speed": _clean_val(blk["fields"].get("speed", {}).get("value")),
                        "volume": _clean_val(blk["fields"].get("volume", {}).get("value")),
                        "locale": clean_locale or guess_locale(code, clean_desc),
                        "type": _clean_val(blk["fields"].get("type", {}).get("value")),
                        "pitch": _clean_val(blk["fields"].get("pitch", {}).get("value")),
                        "sampleRate": _clean_val(blk["fields"].get("sampleRate", {}).get("value")),
                        "param": _clean_val(blk["fields"].get("param", {}).get("value")),
                        "extendUI": _clean_val(blk["fields"].get("extendUI", {}).get("value")),
                        "avatar": av,
                        "avatar_entry": av_entry,
                        "size": size,
                        "files": files,
                        "has_speaker": True,
                    })
            # 标准布局（字节跳动 / 微软）：模型放在 <引擎>/<代号>/ 或
            # <引擎>/<厂商>/<代号>_streaming/ 里，目录名本身就是代号
            file_size = {i.filename: i.file_size for i in infos if not i.is_dir()}
            dir_names = set()
            code_index = {}
            for it in items:
                code_index.setdefault(it["engine"], {})[it["code"].lower()] = it
            for info in infos:
                n = info.filename
                if n.endswith("/"):
                    continue
                parts = n.split("/")
                if len(parts) < 3:
                    continue
                cmap = code_index.get(parts[0])
                if not cmap:
                    continue
                hit = None
                for seg in reversed(parts[1:-1]):
                    key = seg.lower()
                    for suf in ("_streaming", "-streaming", "_stream"):
                        if key.endswith(suf):
                            key = key[:len(key) - len(suf)]
                            break
                    if key in cmap:
                        hit = cmap[key]
                        break
                if hit is None:
                    continue
                hit["size"] += info.file_size
                hit["files"] += 1
                dir_names.add(n)

            # 按文件名代号归属的模型（老布局：<引擎>/<实例>/acoustic/<代号>.voc.dat）
            stem_map = {(e2, stem.lower()): v for (e2, stem), v in models.items()}
            for it in items:
                v = stem_map.get((it["engine"], it["code"].lower()))
                if not v:
                    continue
                for nm in (v[2] if len(v) > 2 else []):
                    if nm in dir_names:
                        continue
                    it["size"] += file_size.get(nm, 0)
                    it["files"] += 1

            # 同族变体（如 BV004-md）没有独立模型目录时，标记为与母代号共用，避免显示成 0 B
            for it in items:
                if it["files"] or not it["has_speaker"]:
                    continue
                base = re.sub(r"[-_](md|hd|pro|plus)$", "", it["code"], flags=re.I)
                if base.lower() == it["code"].lower():
                    continue
                tgt = code_index.get(it["engine"], {}).get(base.lower())
                if tgt is not None and tgt["files"]:
                    it["shared_from"] = tgt["code"]

            # 有模型但没有配置条目的音色
            covered_codes = {}
            for (e2, c2) in covered:
                covered_codes.setdefault(e2, set()).add(c2)
            item_by_code = {(x["engine"], x["code"].lower()): x for x in items
                            if x["has_speaker"]}
            for (ename, stem), v in sorted(models.items()):
                if (ename, stem.lower()) in covered:
                    continue
                names_v = v[2] if len(v) > 2 else []
                rem = [nm for nm in names_v if nm not in dir_names]
                if names_v and not rem:
                    continue
                size = sum(file_size.get(nm, 0) for nm in rem) if rem else v[0]
                files = len(rem) if rem else v[1]
                merged = False
                for c2 in covered_codes.get(ename, ()):
                    if stem.lower().startswith(c2 + "."):
                        tgt = item_by_code.get((ename, c2))
                        if tgt is not None:
                            tgt["size"] += size
                            tgt["files"] += files
                            merged = True
                            break
                if merged:
                    continue
                _preset = _model_preset(ename, stem) or ("", "", "")
                items.append({
                    "key": "%s\u001f%s" % (ename, stem),
                    "mode": "config",
                    "engine": ename,
                    "code": stem,
                    "name": _preset[0],
                    "desc": _preset[1],
                    "gender": _preset[2],
                    "speed": "",
                    "volume": "",
                    "locale": "", "type": "", "pitch": "", "sampleRate": "",
                    "avatar": "",
                    "avatar_entry": by_stem.get(stem.lower()),
                    "size": size,
                    "files": files,
                    "has_speaker": False,
                })
            for ename in sorted(model_engines):
                if ename not in engine_order:
                    engine_order.append(ename)
            result.update({
                "mode": "config",
                "items": _uniq_items(items),
                "cfg_entry": cfg_entry,
                "config_text": cfg_text,
                "engines": engine_order,
                "avatar_map": avatars,
                "icon_count": len(avatars),
            })
            return _attach_engine_labels(result)

    # 老式目录包
    layout = detect_layout(names)
    if layout:
        pre = layout["pre"]
        voices = {}
        icons = {}
        for vid in layout["ids"]:
            voices[vid] = {"files": 0, "size": 0}
        common_files = common_size = 0
        for info in infos:
            n = info.filename
            rest = n[len(pre):] if n.startswith(pre) else None
            vid = rest.split("/")[0] if rest else None
            if vid in voices:
                if not n.endswith("/"):
                    voices[vid]["files"] += 1
                    voices[vid]["size"] += info.file_size
                    if n.lower().endswith(IMAGE_EXTS):
                        icons.setdefault(vid, []).append({"entry": n, "size": info.file_size})
            elif not n.endswith("/"):
                common_files += 1
                common_size += info.file_size
        for lst in icons.values():
            lst.sort(key=_icon_sort_key)
        items = []
        for vid, d in voices.items():
            av = icons.get(vid, [{}])[0].get("entry") if icons.get(vid) else None
            items.append({
                "key": vid, "mode": "folder", "engine": "", "code": vid,
                "name": VOICE_MAP.get(vid.lower(), ""), "desc": "",
                "gender": "", "speed": "", "volume": "",
                "locale": "", "type": "", "pitch": "", "sampleRate": "",
                "avatar": av.rsplit("/", 1)[-1] if av else "",
                "avatar_entry": av, "size": d["size"], "files": d["files"],
                "has_speaker": False,
            })
        result.update({
            "mode": "folder", "items": items, "layout": layout,
            "common_files": common_files, "common_size": common_size,
            "icons": icons, "icon_count": sum(len(v) for v in icons.values()),
        })
    return _attach_engine_labels(result)


# --------------------------------------------------------------------------
# 打包：删除 / 仅保留 / 提取
# --------------------------------------------------------------------------

def _read_zip_config(path):
    entry, text = config_text_of(path)
    if entry is None:
        raise ValueError("包内没有 config.yaml，无法按配置处理")
    return entry, text


def _zip_ensure_dirs(zout, name, written):
    """MultiTTS 的解压器不会自动建父目录，必须显式写目录条目。"""
    parts = name.split("/")[:-1]
    cur = ""
    for p in parts:
        cur = (cur + "/" + p) if cur else p
        d = cur + "/"
        if d not in written:
            zout.writestr(d, b"")
            written.add(d)


def _model_dir_index(infos):
    """(engine, 目录名去后缀小写) -> {目录前缀}"""
    idx = {}
    for info in infos:
        parts = info.filename.split("/")
        if len(parts) < 3:
            continue
        engine = parts[0]
        for i in range(1, len(parts) - 1):
            base = _strip_model_suffix(parts[i])
            low = base.lower()
            for suf in ("_streaming", "-streaming", "_stream"):
                if low.endswith(suf) and len(base) > len(suf):
                    base = base[:len(base) - len(suf)]
                    break
            if base:
                idx.setdefault((engine, base.lower()), set()).add("/".join(parts[:i + 1]) + "/")
    return idx


def build_config_pack(src, dst, keep_keys=None, drop_keys=None, drop_orphan_files=True,
                      engine_labels=None):
    """
    按 config 条目生成新包。
    keep_keys / drop_keys 里是 item["key"]。
    drop_orphan_files=True 时，被删音色的模型文件与头像文件一起删（头像仍被其它音色引用则保留）。
    同时做 MultiTTS 兼容处理：补齐目录条目；字节跳动只保留 midu 模型路径（fanqie 自动搬到 midu）。
    """
    scan = scan_pack(src)
    if scan["mode"] != "config":
        raise ValueError("该包不是 config.yaml 结构，无法按音色条目处理")

    key2item = {it["key"]: it for it in scan["items"]}
    keep = set(keep_keys) if keep_keys is not None else None
    drop = set(drop_keys or ())

    removed = []
    for it in scan["items"]:
        if keep is not None:
            if it["key"] not in keep:
                removed.append(it)
        elif it["key"] in drop:
            removed.append(it)
    if keep is not None and not [it for it in scan["items"] if it["key"] in keep]:
        raise ValueError("至少需要保留一个音色")

    removed_keys = {(it["engine"], it["code"]) for it in removed}
    kept_items = [it for it in scan["items"] if it not in removed]

    cfg_entry, cfg_text = _read_zip_config(src)
    new_cfg = remove_speakers_from_text(cfg_text, removed_keys) if removed_keys else cfg_text

    eng_entry, eng_text, eng_payload = "engines.yaml", None, None
    if engine_labels:
        eng_meta = read_engines_yaml(src)
        eng_entry = eng_meta.get("entry") or "engines.yaml"
        eng_text, _changed, _added = _engine_labels_text(eng_meta.get("text"), engine_labels)
        if eng_text is not None:
            eng_payload = eng_text.encode("utf-8")

    # 需要删除的文件/目录；同时做字节跳动 MultiTTS 路径兼容
    drop_entries = set()
    drop_prefixes = set()
    remap = {}
    with zipfile.ZipFile(src) as z:
        infos = z.infolist()
    dir_idx = _model_dir_index(infos)

    if drop_orphan_files and removed:
        kept_avatars = {(it["avatar"] or "").lower() for it in kept_items}
        for it in removed:
            if it["avatar"] and it["avatar"].lower() not in kept_avatars:
                for name, entry in scan["avatar_map"].items():
                    if name == it["avatar"].lower() or name == it["avatar"].rsplit("/", 1)[-1].lower():
                        drop_entries.add(entry)
            for p in dir_idx.get((it["engine"], it["code"].lower()), ()):
                drop_prefixes.add(p)
        # 老布局：<引擎>/<实例>/acoustic/<代号>.voc.dat 这类按文件名归属的模型
        removed_stems = {}
        for it in removed:
            removed_stems.setdefault(it["engine"], set()).add(it["code"].lower())
        for info in infos:
            n = info.filename
            if n.endswith("/"):
                continue
            parts = n.split("/")
            if len(parts) < 2 or parts[0] not in removed_stems:
                continue
            if _strip_model_suffix(parts[-1]).lower() in removed_stems[parts[0]]:
                drop_entries.add(n)

    has_bytedance = any(it["engine"].lower() == "bytedance" for it in kept_items)
    for it in kept_items:
        dirs = set(dir_idx.get((it["engine"], it["code"].lower()), ()))
        if it["engine"].lower() == "bytedance":
            midu = sorted(d for d in dirs if "/midu/" in d.lower())
            fanqie = sorted(d for d in dirs if "/fanqie/" in d.lower())
            other = sorted(dirs - set(midu) - set(fanqie))

            def _has_weights(d):
                pre = d.lower()
                return any((not i.is_dir()) and i.filename.lower().startswith(pre)
                           and i.filename.lower().endswith("/ptl.dat") for i in infos)

            midu_ok = [d for d in midu if _has_weights(d)]
            chosen = (midu_ok or fanqie or midu or other)
            if chosen:
                keep = chosen[0]
                # MultiTTS 1.8.x 的字节引擎只会读 midu 目录，纯 fanqie / midu 不完整的搬到 midu
                target = keep.replace("/fanqie/", "/midu/") if "/fanqie/" in keep.lower() else keep
                if target != keep:
                    remap[keep] = target
                for d in dirs:
                    if d != keep and d != target:
                        drop_prefixes.add(d)

    # 有字节音色时，fanqie 共享词典也一并丢掉（模型已搬到 midu，midu 自带词典）
    if has_bytedance:
        for it in kept_items:
            if it["engine"].lower() == "bytedance":
                try:
                    new_cfg, _n = update_speaker_config(
                        new_cfg, it["engine"], it["code"], {"param": "midu"})
                except Exception:
                    pass

    tmp = dst + ".tmp"
    zin = zipfile.ZipFile(src)
    try:
        written = set()
        eng_written = False
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                n = info.filename
                if n in drop_entries:
                    continue
                if any(n.startswith(p) for p in drop_prefixes):
                    continue
                name = n
                moved = False
                for old, new in remap.items():
                    if n.startswith(old):
                        name = new + n[len(old):]
                        moved = True
                        break
                if has_bytedance and not moved and name.lower().startswith("bytedance/fanqie/"):
                    continue
                if name == cfg_entry:
                    payload = new_cfg.encode("utf-8")
                elif eng_payload is not None and name == eng_entry:
                    payload = eng_payload
                    eng_written = True
                elif n.endswith("/"):
                    _zip_ensure_dirs(zout, name, written)
                    if name not in written:
                        zout.writestr(name, b"")
                        written.add(name)
                    continue
                else:
                    payload = zin.read(info)
                _zip_ensure_dirs(zout, name, written)
                zout.writestr(name, payload)
            if eng_payload is not None and not eng_written:
                _zip_ensure_dirs(zout, eng_entry, written)
                zout.writestr(eng_entry, eng_payload)
                eng_written = True
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        zin.close()
    os.replace(tmp, dst)

    check = scan_pack(dst)
    return {"output": dst, "scan": check, "removed": removed, "kept": kept_items,
            "removed_entries": len(drop_entries) + len(drop_prefixes)}


def build_folder_pack(src, dst, drop_ids=None, keep_ids=None):
    """老式 voices/<ID>/ 包：删减 / 仅保留。"""
    drop = set(x.lower() for x in (drop_ids or ()))
    keep = set(x.lower() for x in keep_ids) if keep_ids is not None else None
    zin = zipfile.ZipFile(src)
    try:
        layout = detect_layout([i.filename for i in zin.infolist()])
        if layout is None:
            raise ValueError("未能识别包内音色目录")
        pre = layout["pre"]
        ids = {i.lower(): i for i in layout["ids"]}
        tmp = dst + ".tmp"
        try:
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    n = info.filename
                    rest = n[len(pre):] if n.startswith(pre) else None
                    vid = rest.split("/")[0] if rest else None
                    if vid is not None and vid.lower() in ids:
                        lv = vid.lower()
                        skip = (lv in drop) if keep is None else (lv not in keep)
                        if skip:
                            continue
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
            os.replace(tmp, dst)
        except Exception:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass
            raise
    finally:
        zin.close()
    check = scan_pack(dst)
    if not check["items"]:
        os.remove(dst)
        raise ValueError("操作后包内已无任何音色，已删除输出文件")
    return {"output": dst, "scan": check}


def build_pack(src, dst, drop_keys=None, keep_keys=None, engine_labels=None):
    scan = scan_pack(src)
    if scan["mode"] == "config":
        return build_config_pack(src, dst, keep_keys=keep_keys, drop_keys=drop_keys,
                                 engine_labels=engine_labels)
    if scan["mode"] == "folder":
        return build_folder_pack(src, dst, drop_ids=drop_keys, keep_ids=keep_keys)
    raise ValueError("该包没有可识别的音色结构")


# --------------------------------------------------------------------------
# 多包合并：引擎按代码合并，音色代号/头像重名自动让路
# --------------------------------------------------------------------------

def _yaml_code(value):
    return format_scalar(str(value), force_quote=bool(re.match(r"^\d", str(value))))


def _yaml_key(value):
    """config.yaml 的引擎段名：普通代码不加引号，数字/短横线开头加引号。"""
    s = str(value)
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_\-]*", s):
        return s
    return format_scalar(s, force_quote=True)


def _safe_file_stem(value):
    """把音色代号变成安全的文件名主干，避免 Windows/Android 非法字符。"""
    s = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", str(value or "")).strip(" .")
    return s or "voice"


def selection_export_name(src, labels, count):
    """勾选导出文件名：保留原包开头的【离线】等前缀，再拼标签名和数量。

    例：【离线】 BDeTTS - 豆包AI(105)+剪映(2).zip，勾选 10 个「豆包AI」音色
        -> 【离线】 豆包AI - 豆包AI(10).zip
    多标签时用「、」连接，数量写在「勾选(N)」里。
    """
    base = os.path.splitext(os.path.basename(str(src or "")))[0]
    m = re.match(r"^\s*(【[^】]{1,16}】)\s*", base)
    prefix = (m.group(1) + " ") if m else ""
    clean = []
    for value in labels or []:
        s = re.sub(r"\s+", " ", str(value or "")).strip()
        if s and s not in clean:
            clean.append(s)
    if not clean:
        return _safe_file_stem(base + "_勾选导出") + ".zip"
    tag = "、".join(clean)
    if len(clean) == 1:
        stem = "%s - %s(%d)" % (tag, tag, max(0, int(count)))
    else:
        stem = "%s - 勾选(%d)" % (tag, max(0, int(count)))
    if len(prefix + stem) > 110:
        stem = stem[:110 - len(prefix)].rstrip(" .-")
    return _safe_file_stem(prefix + stem) + ".zip"


def export_engine_label_map(items):
    """导出/精简后，让新包的 engines.yaml 标签名跟着留下的音色走。

    返回 {内部代码: 标签名}。同一代码下留下多个标签时用「、」合并，
    因为 MultiTTS 一个引擎代码只能显示一个页签名。
    """
    groups = {}
    for it in items or []:
        engine = (it.get("engine") or "").strip()
        label = (it.get("engine_label") or "").strip()
        if not engine or not label:
            continue
        bucket = groups.setdefault(engine, [])
        if label not in bucket:
            bucket.append(label)
    return {engine: "、".join(labels) for engine, labels in groups.items() if labels}


def _split_engines_entries(text):
    """把 engines.yaml 拆成 header + 每条引擎的原始文本，尽量不改其它字段。"""
    if not text:
        return None, []
    lines = text.splitlines(keepends=True)
    starts = [i for i, raw in enumerate(lines)
              if re.match(r"^\s*-\s*code\s*:", raw.rstrip("\r\n"))]
    if not starts:
        return text, []
    header = "".join(lines[:starts[0]])
    entries = []
    for n, start in enumerate(starts):
        end = starts[n + 1] if n + 1 < len(starts) else len(lines)
        raw_lines = lines[start:end]
        m = re.match(r"^\s*-\s*code\s*:\s*(.*?)(?:\r?\n)?$",
                     raw_lines[0] if raw_lines else "")
        code = _unquote(m.group(1)).strip() if m else ""
        name = ""
        for line in raw_lines[1:]:
            mm = re.match(r"^\s+name\s*:\s*(.*?)(?:\r?\n)?$", line)
            if mm:
                name = _unquote(mm.group(1)).strip()
                break
        entries.append({"code": code, "name": name, "raw": "".join(raw_lines)})
    return header, entries


def _engine_raw_signature(raw):
    """比较同代码引擎时，忽略只影响显示的 name/note，保留 url/param/type 等功能字段。"""
    keep = []
    for line in (raw or "").splitlines():
        if re.match(r"^\s+(name|note)\s*:", line):
            continue
        keep.append(line.rstrip())
    return "\n".join(keep).strip()


def _set_engine_name_in_raw(raw, name):
    lines = raw.splitlines(keepends=True)
    for i, line in enumerate(lines):
        m = re.match(r"^(\s*)name\s*:\s*(.*?)(\r?\n)?$", line)
        if m:
            eol = m.group(3) or ""
            lines[i] = m.group(1) + "name: " + format_scalar(name) + eol
            return "".join(lines)
    for i, line in enumerate(lines):
        m = re.match(r"^(\s*)-\s*code\s*:", line)
        if m:
            eol = "\r\n" if line.endswith("\r\n") else "\n"
            lines.insert(i + 1, m.group(1) + "  name: " + format_scalar(name) + eol)
            return "".join(lines)
    return raw


def _set_block_param_code(raw, old_code, new_code):
    """在线音色的 param 第一段就是发音人代号时，改 code 必须同步改 param。"""
    if not raw or old_code == new_code:
        return raw
    lines = raw.splitlines(keepends=True)
    for i, line in enumerate(lines):
        m = re.match(r"^(\s*)param\s*:\s*(.*?)(\r?\n)?$", line)
        if not m:
            continue
        value = _unquote(m.group(2))
        first, sep, rest = value.partition(",")
        if first.strip().lower() != old_code.lower():
            return raw
        new_value = new_code + ((sep + rest) if sep else "")
        eol = m.group(3) or ""
        lines[i] = m.group(1) + "param: " + format_scalar(new_value) + eol
        return "".join(lines)
    return raw


def _set_block_code(raw, new_code):
    lines = raw.splitlines(keepends=True)
    for i, line in enumerate(lines):
        m = re.match(r"^(\s*)code\s*:\s*(.*?)(\r?\n)?$", line)
        if m:
            eol = m.group(3) or ""
            lines[i] = m.group(1) + "code: " + _yaml_code(new_code) + eol
            return "".join(lines)
    return None


def _set_block_avatar(raw, avatar_name):
    if not avatar_name:
        return raw
    lines = raw.splitlines(keepends=True)
    code_line = None
    for i, line in enumerate(lines):
        m = re.match(r"^(\s*)avatar\s*:\s*(.*?)(\r?\n)?$", line)
        if m:
            eol = m.group(3) or ""
            lines[i] = m.group(1) + "avatar: " + format_scalar(avatar_name) + eol
            return "".join(lines)
        if code_line is None and re.match(r"^\s*code\s*:", line):
            code_line = i
    if code_line is not None:
        old = lines[code_line]
        indent = old[:len(old) - len(old.lstrip())]
        eol = "\r\n" if old.endswith("\r\n") else "\n"
        lines.insert(code_line + 1, indent + "avatar: " + format_scalar(avatar_name) + eol)
        return "".join(lines)
    return raw


def _synth_speaker_block(item, code, avatar_name):
    """给只有模型、没有 config 条目的音色补一个最小 Speaker 块。"""
    def val(key, default):
        v = (item.get(key) or "").strip()
        return v if v else default

    def scalar(v):
        return "null" if v in ("", None) else format_scalar(v)

    lines = [
        "- !!org.nobody.multitts.tts.speaker.Speaker\n",
        "  avatar: %s\n" % scalar(avatar_name),
        "  code: %s\n" % _yaml_code(code),
        "  desc: %s\n" % scalar(item.get("desc")),
        "  extendUI: null\n",
        "  gender: %s\n" % scalar(val("gender", "0")),
        "  locale: %s\n" % scalar(val("locale", "zh-CN")),
        "  name: %s\n" % scalar(val("name", code)),
        "  note: null\n",
        "  param: %s\n" % scalar(item.get("param")),
        "  pitch: %s\n" % scalar(val("pitch", "1.0")),
        "  sampleRate: %s\n" % scalar(val("sampleRate", "16000")),
        "  speed: %s\n" % scalar(val("speed", "1.0")),
        "  type: %s\n" % scalar(val("type", "0")),
        "  volume: %s\n" % scalar(val("volume", "1.0")),
    ]
    return "".join(lines)


def _pack_asset_index(infos):
    """返回 (目录索引, 文件名 stem 索引)，用于找出某个音色自己的模型文件。"""
    dir_idx = _model_dir_index(infos)
    by_stem = {}
    for info in infos:
        n = info.filename
        if info.is_dir() or n.lower().endswith(IMAGE_EXTS) or "/avatar/" in n.lower():
            continue
        parts = n.split("/")
        if len(parts) < 2:
            continue
        stem = _strip_model_suffix(parts[-1]).lower()
        if stem:
            by_stem.setdefault((parts[0], stem), []).append(n)
    return dir_idx, by_stem


def _asset_entries_for_item(infos, dir_idx, by_stem, item):
    engine, code = item["engine"], (item["code"] or "").lower()
    code_dirs = set(dir_idx.get((engine, code), ()))
    param_dirs = set()
    for token in re.split(r"[,/;|\s]+", (item.get("param") or "")):
        token = token.strip().lower()
        if token:
            param_dirs.update(dir_idx.get((engine, token), ()))
    dirs = code_dirs | param_dirs
    entries = set()
    for d in dirs:
        for info in infos:
            if not info.is_dir() and info.filename.startswith(d):
                entries.add(info.filename)
    for n in by_stem.get((engine, code), ()):
        entries.add(n)
    # 只有“按代号建目录”的模型才跟着代号改名；bdetts 这类靠 param 指目录的不能动文件名
    rename_files = bool(code_dirs) or not param_dirs
    return sorted(entries), rename_files


def _rename_asset_entry(entry, engine, old_code, new_code, rename_files=True):
    if old_code == new_code:
        return entry
    parts = entry.split("/")
    if len(parts) >= 2 and parts[0].lower() == engine.lower():
        old_low = old_code.lower()
        hit = False
        for i in range(1, len(parts)):
            seg = parts[i]
            low = seg.lower()
            if low == old_low:
                parts[i] = new_code
                hit = True
            elif low.startswith(old_low) and low[len(old_low):] in ("_streaming", "-streaming", "_stream"):
                parts[i] = new_code + seg[len(old_code):]
                hit = True
        fn = parts[-1]
        stem = _strip_model_suffix(fn)
        if rename_files and (hit or stem.lower() == old_low):
            if stem.lower() == old_low:
                parts[-1] = new_code + fn[len(stem):]
    return "/".join(parts)


def _find_block_raw(parsed, engine, code):
    for eng in parsed.get("engines", []):
        if eng.get("name") != engine:
            continue
        for blk in eng.get("blocks", []):
            got = (blk.get("fields", {}).get("code", {}).get("value") or "").strip()
            if got == code:
                return "".join(parsed["lines"][blk["start"]:blk["end"]])
    # 代号大小写不完全一致时再兜底找一次
    for eng in parsed.get("engines", []):
        if eng.get("name") != engine:
            continue
        for blk in eng.get("blocks", []):
            got = (blk.get("fields", {}).get("code", {}).get("value") or "").strip()
            if got.lower() == code.lower():
                return "".join(parsed["lines"][blk["start"]:blk["end"]])
    return None


def build_merge_plan(paths):
    """扫描多个包，生成合并预览；不改任何源包。"""
    paths = [p for p in paths if p]
    if not paths:
        raise ValueError("没有选择语音包")
    packs, items, errors, warnings = [], [], [], []
    engine_order = []
    used_codes = set()
    code_renames = []
    label_sets = {}
    label_first = {}

    for pi, path in enumerate(paths):
        try:
            scan = scan_pack(path)
        except Exception as ex:
            errors.append("%s：扫描失败（%s）" % (os.path.basename(path), ex))
            continue
        if scan.get("mode") != "config":
            errors.append("%s：不是 config.yaml 结构；老式 voices/<ID>/ 目录包暂不支持合并"
                          % os.path.basename(path))
            continue
        parsed = parse_config(scan.get("config_text") or "")
        parsed_blocks = sum(len(e.get("blocks", [])) for e in parsed.get("engines", []))
        model_only_skipped = 0
        labels = scan.get("engine_labels") or {}
        pack_items = []
        for it in scan.get("items", []):
            engine = (it.get("engine") or "").strip()
            old_code = (it.get("code") or "").strip()
            if not engine or not old_code:
                errors.append("%s：有音色缺引擎或代号，先体检修复" % os.path.basename(path))
                continue
            if not re.fullmatch(r"[A-Za-z0-9_\-]+", engine):
                errors.append("%s：引擎代码「%s」含不支持的字符" % (os.path.basename(path), engine))
                continue
            if "/" in old_code or "\\" in old_code or old_code in (".", ".."):
                errors.append("%s：音色代号「%s」不能包含路径分隔符" % (os.path.basename(path), old_code))
                continue
            # 配置里已有 Speaker 时，扫描器多认出来的纯模型文件（如 f32.ext.dat）不是独立音色
            if not it.get("has_speaker") and parsed_blocks:
                model_only_skipped += 1
                continue
            if engine not in engine_order:
                engine_order.append(engine)
            new_code, n = old_code, 2
            while (engine, new_code.lower()) in used_codes:
                new_code = "%s_%d" % (old_code, n)
                n += 1
            used_codes.add((engine, new_code.lower()))
            block = _find_block_raw(parsed, engine, old_code)
            if block is None and it.get("has_speaker"):
                errors.append("%s：音色「%s/%s」在 config 里找不到对应条目"
                              % (os.path.basename(path), engine, old_code))
                continue
            avatar_entry = it.get("avatar_entry")
            ext = os.path.splitext(it.get("avatar") or "")[1].lower()
            new_avatar = (_safe_file_stem(new_code) + (ext or ".png")) if avatar_entry else ""
            label = it.get("engine_label") or labels.get(engine) or engine
            label_sets.setdefault(engine, set()).add(label)
            if label and engine not in label_first:
                label_first[engine] = label
            if new_code != old_code:
                code_renames.append({
                    "pack": os.path.basename(path), "engine": engine,
                    "old": old_code, "new": new_code, "name": it.get("name") or "",
                })
            item = dict(it)
            item.update({
                "pack_index": pi, "block_raw": block,
                "old_code": old_code, "new_code": new_code,
                "new_avatar": new_avatar, "engine_label": label,
            })
            pack_items.append(item)
            items.append(item)
        if model_only_skipped:
            warnings.append("%s：跳过 %d 个没有 config 条目的纯模型文件，避免生成假音色"
                            % (os.path.basename(path), model_only_skipped))
        if not pack_items:
            warnings.append("%s：没有可合并的音色" % os.path.basename(path))
        packs.append({"path": path, "name": os.path.basename(path),
                      "items": len(pack_items), "labels": labels})

    # 同一引擎代码在不同包里标签不同：保留第一个，给出冲突报告
    label_conflicts = []
    for eng in engine_order:
        labels = sorted(x for x in label_sets.get(eng, set()) if x)
        if len(labels) > 1:
            keep = label_first.get(eng) or labels[0]
            label_conflicts.append({"engine": eng, "labels": labels, "keep": keep})

    # 引擎声明：按代码合并，保留第一条的原始字段
    meta_header, meta_entries, meta_labels, meta_sigs = None, {}, {}, {}
    for pack in packs:
        meta = read_engines_yaml(pack["path"])
        header, entries = _split_engines_entries(meta.get("text"))
        if meta_header is None and header and "engines:" in header:
            meta_header = header
        for e in entries:
            code = e.get("code") or ""
            if not code:
                continue
            sig = _engine_raw_signature(e.get("raw"))
            if code in meta_sigs and sig != meta_sigs[code]:
                errors.append(
                    "%s：引擎代码「%s」的 engines.yaml 配置和前面的包不同"
                    "（URL/密钥/参数不一致），不能硬合并；请先把其中一个改成不同引擎代码"
                    % (pack["name"], code))
                continue
            if code not in meta_entries:
                meta_entries[code] = e
                meta_sigs[code] = sig
                meta_labels[code] = e.get("name") or ""

    chosen_labels = {}
    for eng in engine_order:
        chosen_labels[eng] = (meta_labels.get(eng) or label_first.get(eng) or eng)

    engine_entries = []
    for eng in engine_order:
        e = meta_entries.get(eng)
        if e and e.get("raw"):
            raw = _set_engine_name_in_raw(e["raw"], chosen_labels[eng])
        else:
            raw = ("- code: %s\n  name: %s\n  note: null\n"
                   % (_yaml_code(eng), format_scalar(chosen_labels[eng])))
        engine_entries.append(raw)

    header = meta_header
    if not header or "engines:" not in header:
        header = ("!!org.nobody.multitts.tts.engine.EngineConfig\n"
                  "engines:\n")
    if not header.endswith(("\n", "\r")):
        header += "\n"
    engines_text = header + "".join(
        r if r.endswith(("\n", "\r")) else r + "\n" for r in engine_entries)

    return {
        "paths": paths,
        "packs": packs,
        "items": items,
        "engine_order": engine_order,
        "engine_labels": chosen_labels,
        "engines_text": engines_text,
        "code_renames": code_renames,
        "label_conflicts": label_conflicts,
        "errors": errors,
        "warnings": warnings,
    }


def merge_packs(plan, dst):
    """按 build_merge_plan 的结果写出一个合并包；不修改任何源包。"""
    if plan.get("errors"):
        raise ValueError("合并预览里还有错误，不能写入：\n" + "\n".join(plan["errors"]))
    if not plan.get("items"):
        raise ValueError("没有可合并的音色")
    src_paths = {os.path.normcase(os.path.abspath(p)) for p in plan["paths"]}
    if os.path.normcase(os.path.abspath(dst)) in src_paths:
        raise ValueError("输出文件不能覆盖任何一个源包")

    by_engine = {}
    for it in plan["items"]:
        raw = it.get("block_raw")
        raw = _set_block_code(raw, it["new_code"]) if raw else _synth_speaker_block(
            it, it["new_code"], it.get("new_avatar"))
        if raw is None:
            raise ValueError("音色「%s/%s」无法生成 config 条目"
                             % (it["engine"], it["old_code"]))
        raw = _set_block_param_code(raw, it["old_code"], it["new_code"])
        raw = _set_block_avatar(raw, it.get("new_avatar"))
        by_engine.setdefault(it["engine"], []).append(raw)

    cfg_parts = []
    for eng in plan["engine_order"]:
        blocks = by_engine.get(eng) or []
        if not blocks:
            continue
        cfg_parts.append("%s:\n" % _yaml_key(eng))
        for b in blocks:
            cfg_parts.append(b if b.endswith(("\n", "\r")) else b + "\n")
    cfg_text = "".join(cfg_parts)

    parent = os.path.dirname(os.path.abspath(dst))
    if parent:
        os.makedirs(parent, exist_ok=True)
    tmp = dst + ".tmp"
    written = set()
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            _zip_ensure_dirs(zout, "config.yaml", written)
            zout.writestr("config.yaml", cfg_text.encode("utf-8"))
            written.add("config.yaml")
            _zip_ensure_dirs(zout, "engines.yaml", written)
            zout.writestr("engines.yaml", plan["engines_text"].encode("utf-8"))
            written.add("engines.yaml")
            for eng in plan["engine_order"]:
                # MultiTTS 解压器不自动建目录，头像目录显式补上
                _zip_ensure_dirs(zout, "%s/avatar/x" % eng, written)

            for pi, pack in enumerate(plan["packs"]):
                pack_items = [it for it in plan["items"] if it.get("pack_index") == pi]
                if not pack_items:
                    continue
                with zipfile.ZipFile(pack["path"]) as zin:
                    infos = zin.infolist()
                    dir_idx, by_stem = _pack_asset_index(infos)
                    handled = set()
                    for it in pack_items:
                        if it.get("avatar_entry"):
                            handled.add(it["avatar_entry"])
                            try:
                                data = zin.read(it["avatar_entry"])
                            except KeyError:
                                it["avatar_missing"] = True
                                continue
                            dest = "%s/avatar/%s" % (it["engine"], it["new_avatar"])
                            if dest not in written:
                                _zip_ensure_dirs(zout, dest, written)
                                zout.writestr(dest, data)
                                written.add(dest)
                        asset_entries, rename_files = _asset_entries_for_item(
                            infos, dir_idx, by_stem, it)
                        for entry in asset_entries:
                            handled.add(entry)
                            dest = _rename_asset_entry(entry, it["engine"],
                                                       it["old_code"], it["new_code"],
                                                       rename_files)
                            if dest in written:
                                continue
                            try:
                                data = zin.read(entry)
                            except KeyError:
                                continue
                            _zip_ensure_dirs(zout, dest, written)
                            zout.writestr(dest, data)
                            written.add(dest)

                    # 共享词典/图标等：不重复写；头像和已归到音色的模型不再走这里
                    for info in infos:
                        n = info.filename
                        if info.is_dir() or n in handled:
                            continue
                        if n.lower() in ("config.yaml", "config.yml",
                                         "engines.yaml", "engines.yml"):
                            continue
                        if "/avatar/" in n.lower():
                            continue
                        if n in written:
                            continue
                        _zip_ensure_dirs(zout, n, written)
                        zout.writestr(n, zin.read(info))
                        written.add(n)
        os.replace(tmp, dst)
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise

    check = None
    try:
        check = scan_pack(dst)
    except Exception:
        try:
            os.remove(dst)
        except OSError:
            pass
        raise
    if not check.get("items"):
        try:
            os.remove(dst)
        except OSError:
            pass
        raise ValueError("合并后没有音色，已删除输出文件")
    return {"output": dst, "scan": check, "items": len(plan["items"]),
            "engines": plan["engine_order"], "code_renames": plan["code_renames"],
            "label_conflicts": plan["label_conflicts"]}


# --------------------------------------------------------------------------
# 写回 config / 头像 / 模型改名
# --------------------------------------------------------------------------

def _rewrite_entry(src, entry_name, payload):
    tmp = src + ".tmp"
    zin = zipfile.ZipFile(src)
    found = False
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename == entry_name:
                    zout.writestr(info, payload)
                    found = True
                else:
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
            if not found:
                zi = zipfile.ZipInfo(entry_name)
                zi.date_time = time.localtime()[:6]
                zi.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(zi, payload)
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        zin.close()
    os.replace(tmp, src)


def save_speaker(src, engine, code, changes, allow_add=False):
    """
    把字段改动写回 config.yaml。
    allow_add=True 时，找不到该条目会按 changes 新增一条（用于只有模型的音色）。
    返回 (config 条目名, 改动数, 是否新增)。
    """
    entry, text = _read_zip_config(src)
    try:
        new_text, n = update_speaker_config(text, engine, code, changes)
        added = False
    except ValueError:
        if not allow_add:
            raise
        fields = dict(changes)
        fields.setdefault("code", code)
        new_text = add_speaker_config(text, engine, fields)
        n = len(changes)
        added = True
    _rewrite_entry(src, entry, new_text.encode("utf-8"))
    return entry, n, added


def apply_speaker_names(src, updates):
    """批量写名称/描述，只重写一次 zip。

    updates 每项：(engine, code, name, allow_add[, desc])。
    name 为空表示只改描述；desc 为空表示只改名称。
    """
    entry, text = _read_zip_config(src)
    new_text = text
    changed = added = 0
    for upd in updates:
        engine, code, name, allow_add = upd[:4]
        desc = upd[4] if len(upd) > 4 else ""
        changes = {}
        if name:
            changes["name"] = name
        if desc:
            changes["desc"] = desc
        if not changes:
            continue
        try:
            new_text, n = update_speaker_config(new_text, engine, code, changes)
            changed += n
        except ValueError:
            if not allow_add:
                raise
            fields = {"code": code}
            if name:
                fields["name"] = name
            if desc:
                fields["desc"] = desc
            new_text = add_speaker_config(new_text, engine, fields)
            changed += len(changes)
            added += 1
    _rewrite_entry(src, entry, new_text.encode("utf-8"))
    return changed, added


def _rename_model_entries(src, engine, old_code, new_code):
    """把 <engine>/.../<old_code>.* 改名为 <engine>/.../<new_code>.*，返回改名列表。"""
    renamed = []
    tmp = src + ".tmp"
    zin = zipfile.ZipFile(src)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                n = info.filename
                parts = n.split("/")
                if (len(parts) >= 2 and parts[0] == engine and not n.endswith("/")
                        and _strip_model_suffix(parts[-1]).lower() == old_code.lower()):
                    suffix = parts[-1][len(_strip_model_suffix(parts[-1])):]
                    parts[-1] = new_code + suffix
                    new_name = "/".join(parts)
                    renamed.append((n, new_name))
                    zout.writestr(new_name, zin.read(info))
                else:
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        zin.close()
    os.replace(tmp, src)
    return renamed


def rename_speaker_code(src, engine, old_code, new_code):
    """改 code：先改 config，再同步改模型文件名与 avatar 文件名。"""
    new_code = (new_code or "").strip()
    if not new_code:
        raise ValueError("新 ID 不能为空")
    if not re.fullmatch(r"[A-Za-z0-9_\-\.]+", new_code):
        raise ValueError("新 ID 只能用字母、数字、下划线、短横线、点")
    if new_code.lower() == old_code.lower():
        return {"code": new_code, "renamed_files": [], "config_changed": 0}

    scan = scan_pack(src)
    for it in scan["items"]:
        if it["engine"] == engine and it["code"].lower() == new_code.lower():
            raise ValueError("该引擎下已存在 ID：%s" % new_code)

    entry, text = _read_zip_config(src)
    changes = {"code": new_code}
    try:
        parsed = parse_config(text)
        _, blk = _find_block(parsed, engine, old_code)
        if blk is not None:
            desc = _clean_val(blk["fields"].get("desc", {}).get("value"))
            if desc == old_code:
                changes["desc"] = new_code
            # 在线音色的 param 第一段就是发音人代号，改 code 时必须同步
            param = _clean_val(blk["fields"].get("param", {}).get("value"))
            if param:
                first, _, rest = param.partition(",")
                if first.strip() == old_code:
                    changes["param"] = new_code + (("," + rest) if rest else "")
    except Exception:
        pass

    new_text, n = None, 0
    try:
        new_text, n = update_speaker_config(text, engine, old_code, changes)
    except ValueError:
        # 该 ID 还没有配置条目（纯模型包）：直接新增一条
        new_text = add_speaker_config(text, engine, {"code": new_code})
        n = 1
    _rewrite_entry(src, entry, new_text.encode("utf-8"))
    renamed = _rename_model_entries(src, engine, old_code, new_code)

    # 头像文件名等于旧 code 时一起改名并更新 avatar 字段
    av_name = None
    for it in scan["items"]:
        if it["engine"] == engine and it["code"] == old_code:
            av_name = it["avatar"]
            break
    if av_name:
        stem = av_name.rsplit(".", 1)[0]
        if stem.lower() == old_code.lower():
            ext = av_name[len(stem):]
            new_av = new_code + ext
            _rename_avatar_file(src, engine, av_name, new_av)
            entry2, text2 = _read_zip_config(src)
            new_text2, n2 = update_speaker_config(text2, engine, new_code, {"avatar": new_av})
            _rewrite_entry(src, entry2, new_text2.encode("utf-8"))

    return {"code": new_code, "renamed_files": renamed, "config_changed": n}


def _move_engine_files(src, old_engine, code, new_engine, avatar_name=None):
    """把 <old>/…/<code>.* 以及该音色的头像搬到 <new>/ 下，返回 [(旧, 新)]。"""
    tmp = src + ".tmp"
    zin = zipfile.ZipFile(src)
    moved = []
    try:
        names = set(zin.namelist())
        mapping = {}
        for info in zin.infolist():
            n = info.filename
            parts = n.split("/")
            if len(parts) < 2 or parts[0] != old_engine or n.endswith("/"):
                continue
            is_avatar = len(parts) >= 3 and parts[-2].lower() == "avatar"
            if is_avatar:
                if not avatar_name or parts[-1].lower() != avatar_name.lower():
                    continue
            else:
                stem = _strip_model_suffix(parts[-1]).lower()
                if stem != (code or "").lower():
                    continue
            dest = "/".join([new_engine] + parts[1:])
            if dest in names:
                raise ValueError("目标引擎下已存在同名文件：%s" % dest)
            mapping[n] = dest
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                n = info.filename
                if n in mapping:
                    zout.writestr(mapping[n], zin.read(info))
                    moved.append((n, mapping[n]))
                else:
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        zin.close()
    os.replace(tmp, src)
    return moved


def move_speaker_engine(src, old_engine, code, new_engine):
    """
    把一条音色搬到另一个引擎分组（App 顶部那些标签页）。
    搬 config 里的 Speaker 块 + 模型文件 + 头像；旧引擎空了就把引擎键一起删掉。
    没有配置条目的音色（只有模型）也可以搬，只搬文件。
    """
    new_engine = (new_engine or "").strip()
    if not new_engine:
        raise ValueError("目标引擎不能为空")
    if not re.fullmatch(r"[A-Za-z0-9_\-\.]+", new_engine):
        raise ValueError("引擎名只能用字母、数字、下划线、短横线、点")
    if new_engine == old_engine:
        return {"engine": new_engine, "moved_files": [], "config": False}

    entry, text = _read_zip_config(src)
    parsed = parse_config(text)
    _, blk = _find_block(parsed, old_engine, code)
    avatar_name = None
    if blk is not None:
        avatar_name = _clean_avatar_name(blk["fields"].get("avatar", {}).get("value")) or None

    renamed = []
    if blk is not None:
        lines = parsed["lines"]
        eol = "\r\n" if any(l.endswith("\r\n") for l in lines) else "\n"
        block_lines = list(lines[blk["start"]:blk["end"]])
        if block_lines and not block_lines[-1].endswith(("\n", "\r")):
            block_lines[-1] = block_lines[-1] + eol
        rest = lines[:blk["start"]] + lines[blk["end"]:]
        rest_text = "".join(rest)
        parsed2 = parse_config(rest_text)
        target = None
        for e in parsed2["engines"]:
            if e["name"] == new_engine:
                target = e
                break
        if target is None:
            if rest and not rest[-1].endswith(("\n", "\r")):
                rest[-1] = rest[-1] + eol
            new_lines = rest + ["%s:%s" % (new_engine, eol)] + block_lines
        else:
            if target["blocks"]:
                idx = target["blocks"][-1]["end"]
            else:
                idx = target["key_line"] + 1
            new_lines = rest[:idx] + block_lines + rest[idx:]
        new_text = "".join(new_lines)

        # 旧引擎搬空后删掉引擎键，别留空段
        p3 = parse_config(new_text)
        l3 = p3["lines"]
        for e in p3["engines"]:
            if e["name"] == old_engine and not e["blocks"]:
                l3[e["key_line"]:e["key_line"] + 1] = []
        new_text = "".join(l3)
        _rewrite_entry(src, entry, new_text.encode("utf-8"))

    renamed = _move_engine_files(src, old_engine, code, new_engine, avatar_name)
    return {"engine": new_engine, "moved_files": renamed, "config": blk is not None}


def _rename_avatar_file(src, engine, old_name, new_name):
    tmp = src + ".tmp"
    zin = zipfile.ZipFile(src)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                n = info.filename
                parts = n.split("/")
                in_engine_avatar = (len(parts) >= 3 and parts[0] == engine
                                    and parts[-2].lower() == "avatar")
                if in_engine_avatar and parts[-1].lower() == old_name.lower():
                    zout.writestr("/".join(parts[:-1] + [new_name]), zin.read(info))
                else:
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
    finally:
        zin.close()
    os.replace(tmp, src)


# --------------------------------------------------------------------------
# 头像素材库：从有头像的语音包里收集，按性别复用
# --------------------------------------------------------------------------

AVATAR_EXTS = (".png", ".jpg", ".jpeg", ".webp", ".gif")
AVATAR_MALE_HINTS = ("man", "male", "boy", "gentleman", "dashu", "xiong")
AVATAR_FEMALE_HINTS = ("woman", "female", "girl", "lady", "nv", "sister")
_AVATAR_POOL_CACHE = {}


def avatar_ignore_path(root):
    return os.path.join(os.path.abspath(root or ""), ".avatar_ignore.json")


def load_avatar_ignore(root):
    p = avatar_ignore_path(root)
    data = {"items": [], "packs": []}
    try:
        with open(p, "r", encoding="utf-8") as fh:
            raw = json.load(fh)
        if isinstance(raw, dict):
            data["items"] = [str(x) for x in raw.get("items", [])]
            data["packs"] = [str(x) for x in raw.get("packs", [])]
    except Exception:
        pass
    return data


def save_avatar_ignore(root, data):
    p = avatar_ignore_path(root)
    try:
        with open(p, "w", encoding="utf-8") as fh:
            json.dump({"items": sorted(set(data.get("items", []))),
                       "packs": sorted(set(data.get("packs", [])))},
                      fh, ensure_ascii=False, indent=1)
        return True
    except Exception:
        return False


def clear_avatar_pool_cache():
    _AVATAR_POOL_CACHE.clear()

# 年龄感：0 童 / 1 少年少女 / 2 青年 / 3 成熟 / 4 中老年
AGE_HINTS = (
    ("老爷爷", 4), ("老奶奶", 4), ("爷爷", 4), ("奶奶", 4), ("长者", 4),
    ("老年", 4), ("沧桑", 4), ("阿姨", 4), ("婆婆", 4), ("评书", 4),
    ("萝莉", 0), ("宝宝", 0), ("儿童", 0), ("小奶", 0), ("幼儿", 0), ("童声", 0),
    ("少年", 1), ("少女", 1), ("学生", 1), ("妹妹", 1), ("弟弟", 1), ("正太", 1),
    ("大叔", 3), ("御姐", 3), ("淑女", 3), ("成熟", 3), ("磁性", 3), ("稳重", 3),
    ("知性", 3), ("干练", 3), ("儒雅", 3),
    ("青年", 2), ("小哥", 2), ("小姐", 2), ("甜美", 2), ("清朗", 2), ("阳光", 2),
    ("邻家", 2), ("活泼", 2), ("温柔", 2), ("清亮", 2), ("自然", 2),
)
AGE_FILE_HINTS = (("old", 4), ("elder", 4), ("kid", 0), ("child", 0), ("baby", 0),
                  ("boy", 1), ("girl", 1))

# 目标名字里的气质词 → 优先找素材库里同类气质的头像
AGE_STYLE_GROUPS = (
    (("大叔", "大爷", "伯伯", "老"), ("叔", "老", "爷", "伯")),
    (("儒雅", "稳重", "磁性", "浑厚"), ("儒雅", "稳重", "磁性", "老师", "先生")),
    (("爷爷", "奶奶", "长者"), ("爷爷", "奶奶", "老", "翁", "婆")),
    (("少年", "正太", "学生"), ("少年", "正太", "学生", "男孩")),
    (("少女", "妹妹", "萝莉", "童"), ("少女", "萝莉", "童", "妹妹", "女孩")),
    (("御姐", "淑女", "知性"), ("御姐", "淑女", "知性", "姐")),
    (("青年", "阳光", "清朗"), ("青年", "阳光", "朗", "少年")),
    (("甜美", "甜"), ("甜美", "甜", "可爱", "少女")),
)


def _style_prefs(text):
    s = re.sub(r"[\s_\-]+", "", text or "")
    for keys, prefs in AGE_STYLE_GROUPS:
        if any(k in s for k in keys):
            return prefs
    return ()


def infer_age_rank(text):
    """从名字/描述里猜年龄感档位；猜不出返回 None。"""
    s = re.sub(r"[\s_\-]+", "", text or "")
    if not s:
        return None
    for word, rank in AGE_HINTS:
        if word in s:
            return rank
    low = (text or "").lower()
    for word, rank in AGE_FILE_HINTS:
        if word in low:
            return rank
    return None


def avatar_gender_hint(name):
    low = (name or "").lower()
    if any(k in low for k in AVATAR_FEMALE_HINTS):
        return "0"
    if any(k in low for k in AVATAR_MALE_HINTS):
        return "1"
    return ""


def build_avatar_pool(root):
    """扫 root 下所有 zip，收集 <引擎>/avatar/ 里的图片，能对上性别的标上性别。"""
    root = os.path.abspath(root or "")
    ignore = load_avatar_ignore(root)
    blocked_items = set(ignore.get("items") or [])
    blocked_packs = {x.lower() for x in (ignore.get("packs") or [])}
    ckey = (root, tuple(sorted(blocked_items)), tuple(sorted(blocked_packs)))
    hit = _AVATAR_POOL_CACHE.get(ckey)
    if hit:
        return hit
    items, seen = [], set()
    packs = 0
    for dirpath, _dirs, files in os.walk(root):
        for fn in files:
            if not fn.lower().endswith(".zip"):
                continue
            p = os.path.join(dirpath, fn)
            if os.path.basename(p).lower() in blocked_packs:
                continue
            packs += 1
            try:
                with zipfile.ZipFile(p) as z:
                    names = z.namelist()
                    avs = {}
                    for n in names:
                        if n.endswith("/") or not n.lower().endswith(AVATAR_EXTS):
                            continue
                        if "/avatar/" in n.lower():
                            avs.setdefault(n.rsplit("/", 1)[-1].lower(), n)
                    if not avs:
                        continue
                    genders = {}
                    owners = {}
                    if "config.yaml" in names:
                        try:
                            text = z.read("config.yaml").decode("utf-8", "replace")
                            for eng in parse_config(text)["engines"]:
                                for blk in eng["blocks"]:
                                    av = _clean_avatar_name(
                                        blk["fields"].get("avatar", {}).get("value") or "")
                                    g = _clean_val(blk["fields"].get("gender", {}).get("value"))
                                    base = av.rsplit("/", 1)[-1].lower()
                                    if base not in avs:
                                        continue
                                    if g in ("0", "1"):
                                        genders[base] = g
                                    owners[base] = " ".join((
                                        _clean_val(blk["fields"].get("name", {}).get("value")),
                                        _clean_val(blk["fields"].get("desc", {}).get("value"))))
                        except Exception:
                            pass
                    for base, entry in avs.items():
                        info = z.getinfo(entry)
                        if info.file_size < 1500:
                            continue
                        if ("%s|%s" % (p, entry)) in blocked_items:
                            continue
                        key = (base, info.file_size)
                        if key in seen:
                            continue
                        seen.add(key)
                        items.append({
                            "zip": p, "entry": entry, "base": base,
                            "ext": os.path.splitext(base)[1].lower(),
                            "gender": genders.get(base) or avatar_gender_hint(base),
                            "owner": owners.get(base, ""),
                            "age": infer_age_rank(owners.get(base, "") or base),
                            "size": info.file_size, "pack": os.path.basename(p)})
            except Exception:
                continue
    out = {"root": root, "packs": packs, "items": items,
           "ignored_items": len(blocked_items), "ignored_packs": len(blocked_packs)}
    _AVATAR_POOL_CACHE[ckey] = out
    return out


def _pick_avatar(pool_items, gender, used, cursor, age=None, text=""):
    """同性别 → 气质相近（大叔/少年/御姐…）→ 年龄感最接近 → 尽量不重复。"""
    if not gender:
        return None
    same = [c for c in pool_items if c["gender"] == gender]
    if not same:
        return None
    prefs = _style_prefs(text)

    def _rank(c):
        style = 0 if (prefs and any(p in (c.get("owner") or "") for p in prefs)) else 1
        dist = abs(c["age"] - age) if (age is not None and c.get("age") is not None) else 99
        return (style, dist)

    ordered = sorted(same, key=_rank)
    known = [c for c in ordered if _rank(c)[1] < 99]
    for c in (known or ordered):
        if (c["zip"], c["entry"]) not in used:
            return c
    return (known or ordered)[0]


def autofill_avatars(pack_path, pool_items, overwrite=False):
    """给没头像的音色按性别 + 年龄感配图：一次重打包，写完同步 avatar 字段。"""
    scan = scan_pack(pack_path)
    if scan["mode"] != "config":
        return []
    picks = []
    used, cursor = set(), [0]
    for it in scan["items"]:
        if not it.get("has_speaker") or not it.get("code"):
            continue
        if not overwrite and (it.get("avatar_entry") or it.get("avatar")):
            continue
        gender = it.get("gender") or ""
        if gender not in ("0", "1"):
            continue
        label = (it.get("name") or "") + " " + (it.get("desc") or "")
        age = infer_age_rank(label)
        c = _pick_avatar(pool_items, gender, used, cursor, age, label)
        if not c:
            continue
        used.add((c["zip"], c["entry"]))
        safe = re.sub(r"[^\w\-\.]", "_", it["code"]) or "avatar"
        arc = "%s/avatar/%s%s" % (it["engine"], safe, c["ext"] or ".png")
        picks.append({"item": it, "src": c, "arc": arc})
    if not picks:
        return []

    entry, text = _read_zip_config(pack_path)
    cur = text
    for p in picks:
        p["name"] = p["arc"].rsplit("/", 1)[-1]
        cur, _n = update_speaker_config(
            cur, p["item"]["engine"], p["item"]["code"], {"avatar": p["name"]})

    adds = {}
    for p in picks:
        with zipfile.ZipFile(p["src"]["zip"]) as z:
            adds[p["arc"]] = z.read(p["src"]["entry"])

    tmp = pack_path + ".tmp"
    zin = zipfile.ZipFile(pack_path)
    try:
        written = {i.filename for i in zin.infolist() if i.is_dir()}
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                n = info.filename
                if n == entry:
                    zout.writestr(info, cur.encode("utf-8"))
                elif n in adds:
                    continue
                else:
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
            for arc, data in adds.items():
                _zip_ensure_dirs(zout, arc, written)
                zi = zipfile.ZipInfo(arc)
                zi.date_time = time.localtime()[:6]
                zi.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(zi, data)
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        zin.close()
    os.replace(tmp, pack_path)
    return [{"code": p["item"]["code"], "name": p["item"].get("name") or "",
             "avatar": p["name"], "from": p["src"]["pack"]} for p in picks]


def replace_avatar(src, engine, code, image_bytes, avatar_name=None):
    """
    写头像：默认沿用已有的 avatar 文件名，没有就用 <code>.png。
    文件写进 <engine>/avatar/，同时把 avatar 字段写回 config。
    """
    scan = scan_pack(src)
    cur = None
    for it in scan["items"]:
        if it["engine"] == engine and it["code"] == code:
            cur = it
            break
    if cur is None:
        raise ValueError("包内没有该音色")

    name = avatar_name or (cur["avatar"] or "").rsplit("/", 1)[-1]
    if not name:
        name = code + ".png"

    avatar_dir = engine + "/avatar/"
    target = avatar_dir + name

    tmp = src + ".tmp"
    zin = zipfile.ZipFile(src)
    replaced = False
    try:
        written = {i.filename for i in zin.infolist() if i.is_dir()}
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                n = info.filename
                if n.lower() == target.lower():
                    zout.writestr(info, image_bytes)
                    replaced = True
                else:
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
            if not replaced:
                _zip_ensure_dirs(zout, target, written)
                zi = zipfile.ZipInfo(target)
                zi.date_time = time.localtime()[:6]
                zi.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(zi, image_bytes)
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        zin.close()
    os.replace(tmp, src)

    # 同步 avatar 字段（没有这个条目就补一条配置）
    try:
        save_speaker(src, engine, code, {"avatar": name}, allow_add=True)
    except Exception:
        pass
    return target


# --------------------------------------------------------------------------
# 批量改字段 / 批量写头像 / 重复代号 / 备份 / 清单
# --------------------------------------------------------------------------

def batch_update_speakers(src, edits):
    """一次重打包写入多条音色的字段。edits=[(engine, code, {field: value}), ...]"""
    entry, text = _read_zip_config(src)
    cur, total, done = text, 0, []
    for engine, code, changes in edits:
        changes = {k: v for k, v in (changes or {}).items() if v is not None}
        if not changes:
            continue
        cur, n = update_speaker_config(cur, engine, code, changes)
        total += n
        done.append({"engine": engine, "code": code, "fields": changes, "n": n})
    if total:
        _rewrite_entry(src, entry, cur.encode("utf-8"))
    return {"fields": total, "items": done}


def batch_replace_avatars(src, assignments):
    """一次重打包给多条音色写头像。assignments=[{engine, code, data, name?}]"""
    scan = scan_pack(src)
    by = {(it["engine"], it["code"]): it for it in scan["items"]}
    plan, targets = [], {}
    for a in assignments:
        it = by.get((a.get("engine"), a.get("code")))
        if not it:
            continue
        name = a.get("name") or (it.get("avatar") or "").rsplit("/", 1)[-1]
        if not name:
            name = a["code"] + ".png"
        arc = "%s/avatar/%s" % (a["engine"], name)
        plan.append({"item": it, "arc": arc, "data": a["data"], "name": name})
        targets[arc.lower()] = plan[-1]
    if not plan:
        return []
    tmp = src + ".tmp"
    zin = zipfile.ZipFile(src)
    hit = set()
    try:
        written = {i.filename for i in zin.infolist() if i.is_dir()}
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                n = info.filename
                if n.lower() in targets:
                    zout.writestr(info, targets[n.lower()]["data"])
                    hit.add(n.lower())
                else:
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
            for low, p in targets.items():
                if low in hit:
                    continue
                _zip_ensure_dirs(zout, p["arc"], written)
                zi = zipfile.ZipInfo(p["arc"])
                zi.date_time = time.localtime()[:6]
                zi.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(zi, p["data"])
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        zin.close()
    os.replace(tmp, src)
    batch_update_speakers(src, [(p["item"]["engine"], p["item"]["code"],
                                 {"avatar": p["name"]}) for p in plan])
    return [p["arc"] for p in plan]


def find_duplicate_codes(scan):
    """同一个引擎里代号重复（不区分大小写）的组。"""
    groups = {}
    for it in (scan or {}).get("items", []):
        if not it.get("has_speaker"):
            continue
        groups.setdefault((it["engine"], it["code"].lower()), []).append(it)
    return [{"engine": k[0], "code": v[0]["code"], "items": v}
            for k, v in groups.items() if len(v) > 1]


def fix_duplicate_codes(src, log=None):
    """重复代号除第一个外依次改成 code_2、code_3…，模型和头像跟着改名。"""
    scan = scan_pack(src)
    dups = find_duplicate_codes(scan)
    if not dups:
        return []
    existing = {(it["engine"], it["code"].lower()) for it in scan["items"]}
    done = []
    for g in dups:
        engine = g["engine"]
        keep = g["items"][0]
        for it in g["items"][1:]:
            base = re.sub(r"_\d+$", "", it["code"])
            n = 2
            while (engine, ("%s_%d" % (base, n)).lower()) in existing:
                n += 1
            new = "%s_%d" % (base, n)
            r = rename_speaker_code(src, engine, it["code"], new)
            existing.discard((engine, it["code"].lower()))
            existing.add((engine, new.lower()))
            done.append({"engine": engine, "old": it["code"], "new": new,
                         "files": len(r["renamed_files"])})
            if log:
                log("重复代号 %s/%s → %s（改名文件 %d 个）" % (
                    engine, it["code"], new, len(r["renamed_files"])))
    return done


def missing_model_items(scan):
    """配置里有、但包内一个模型文件都没有的音色（在线引擎不算）。"""
    out = []
    for it in (scan or {}).get("items", []):
        if not it.get("has_speaker") or it.get("shared_from"):
            continue
        if (it.get("engine") or "") in ONLINE_ENGINES:
            continue
        if (it.get("type") or "") == "1":
            continue
        if not it.get("files"):
            out.append(it)
    return out


def list_backups(path):
    """列出同目录下该包的所有 .bak / .bak.xxx 备份。"""
    d = os.path.dirname(os.path.abspath(path))
    base = os.path.basename(path)
    out = []
    try:
        for fn in os.listdir(d):
            if fn == base or not fn.startswith(base + ".bak"):
                continue
            p = os.path.join(d, fn)
            if not os.path.isfile(p):
                continue
            st = os.stat(p)
            out.append({"path": p, "name": fn, "size": st.st_size, "mtime": st.st_mtime})
    except Exception:
        pass
    out.sort(key=lambda x: x["mtime"], reverse=True)
    return out


def export_inventory_csv(scan, dst):
    """把当前扫描结果导成 CSV（UTF-8 BOM，Excel 直接打开不乱码）。"""
    import csv
    cols = ("内部代码", "标签名", "代号", "名称", "描述", "性别", "类型", "语言",
            "语速", "音量", "音调", "采样率", "头像", "模型文件数", "模型大小(B)", "状态")
    n = 0
    with open(dst, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(cols)
        for it in (scan or {}).get("items", []):
            g = {"0": "女", "1": "男"}.get(it.get("gender"), "")
            t = {"0": "离线", "1": "在线", "2": "其它"}.get(it.get("type"), "")
            state_txt = []
            if not it.get("has_speaker"):
                state_txt.append("无配置条目")
            if not it.get("files") and not it.get("shared_from") \
                    and (it.get("engine") or "") not in ONLINE_ENGINES:
                state_txt.append("缺模型")
            if it.get("shared_from"):
                state_txt.append("共用 " + it["shared_from"])
            w.writerow((it.get("engine") or "目录", it.get("engine_label") or "",
                        it.get("code") or "", it.get("name") or "",
                        it.get("desc") or "", g, t, it.get("locale") or "",
                        it.get("speed") or "", it.get("volume") or "",
                        it.get("pitch") or "", it.get("sampleRate") or "",
                        "有" if it.get("avatar_entry") else "无",
                        it.get("files") or 0, it.get("size") or 0,
                        "；".join(state_txt)))
            n += 1
    return n


# --------------------------------------------------------------------------
# 备注名（本地，不改包体）
# --------------------------------------------------------------------------

def names_sidecar_path(pack_path):
    return pack_path + ".names.json"


def load_names(pack_path):
    p = names_sidecar_path(pack_path)
    if not os.path.exists(p):
        return {}
    try:
        import json
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        return {str(k): str(v) for k, v in data.items() if str(v).strip()}
    except Exception:
        return {}


def save_names(pack_path, mapping):
    import json
    p = names_sidecar_path(pack_path)
    mapping = {k: v for k, v in mapping.items() if v and v.strip()}
    if not mapping:
        if os.path.exists(p):
            os.remove(p)
        return None
    with open(p, "w", encoding="utf-8") as f:
        json.dump(mapping, f, ensure_ascii=False, indent=2)
    return p


def backup_file(path):
    bak = path + ".bak"
    if not os.path.exists(bak):
        shutil.copy2(path, bak)
        return bak
    return None


def guess_description(name, gender="", engine="", code=""):
    """按音色名称里的特征词推断描述；推断不出返回空串（不瞎编）。"""
    s = re.sub(r"[\s_\-]+", "", name or "")
    if not s:
        return ""
    for keys, fdesc, mdesc in DESC_RULES:
        if not any(k in s for k in keys):
            continue
        if s.endswith(DESC_SUFFIXES):
            return s
        if gender == "1":
            return mdesc
        if gender == "0":
            return fdesc
        return fdesc if any(h in s for h in FEMALE_HINTS) else mdesc
    return ""


def suggest_descriptions(scan, overwrite=False):
    """从扫描结果里挑出空描述的音色，给出推断值。"""
    out = []
    for it in scan.get("items", []):
        if not it.get("has_speaker") or not it.get("code"):
            continue
        if it.get("desc") and not overwrite:
            continue
        guess = guess_description(it.get("name"), it.get("gender"),
                                  it.get("engine"), it.get("code"))
        if guess and guess != it.get("desc"):
            out.append({"key": it["key"], "engine": it["engine"], "code": it["code"],
                        "name": it.get("name") or "", "desc": it.get("desc") or "",
                        "guess": guess})
    return out


def autofill_descriptions(path, only=None, overwrite=False):
    """把推断出的描述写回 config.yaml；只动 desc 行，写前备份 .bak。"""
    entry, text = _read_zip_config(path)
    parsed = parse_config(text)
    done = []
    cur = text
    for eng in parsed["engines"]:
        for blk in eng["blocks"]:
            code = _clean_val(blk["fields"].get("code", {}).get("value"))
            if not code:
                continue
            name = _clean_val(blk["fields"].get("name", {}).get("value"))
            desc = _clean_val(blk["fields"].get("desc", {}).get("value"))
            if desc and not overwrite:
                continue
            gender = _clean_val(blk["fields"].get("gender", {}).get("value"))
            guess = guess_description(name, gender, eng["name"], code)
            if not guess or guess == desc:
                continue
            if only is not None and ("%s\u001f%s" % (eng["name"], code)) not in only:
                continue
            cur, _n = update_speaker_config(cur, eng["name"], code, {"desc": guess})
            done.append({"engine": eng["name"], "code": code, "name": name,
                         "desc": desc, "guess": guess})
    if done:
        backup_file(path)
        _rewrite_entry(path, entry, cur.encode("utf-8"))
    return done


SAMPLE_EXTS = (".wav", ".mp3", ".m4a", ".flac", ".ogg", ".aac", ".opus", ".amr")


def _pcm_to_floats(raw, sampwidth, channels):
    import array
    if sampwidth == 1:
        vals = [(b - 128) / 128.0 for b in raw]
    elif sampwidth == 2:
        a = array.array("h")
        a.frombytes(raw)
        if sys.byteorder == "big":
            a.byteswap()
        vals = [v / 32768.0 for v in a]
    elif sampwidth == 3:
        vals = []
        for i in range(0, len(raw) - 2, 3):
            v = raw[i] | (raw[i + 1] << 8) | (raw[i + 2] << 16)
            if v & 0x800000:
                v -= 0x1000000
            vals.append(v / 8388608.0)
    elif sampwidth == 4:
        a = array.array("i")
        a.frombytes(raw)
        if sys.byteorder == "big":
            a.byteswap()
        vals = [v / 2147483648.0 for v in a]
    else:
        raise ValueError("不支持 %d 字节采样" % sampwidth)
    if channels > 1:
        vals = [sum(vals[i:i + channels]) / channels
                for i in range(0, len(vals) - channels + 1, channels)]
    return vals


def read_audio_mono(path, target_sr=16000):
    """读音频为单声道 float 列表；wav 走标准库，其它格式交给 ffmpeg（有才用）。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".wav":
        import wave
        with wave.open(path, "rb") as wf:
            ch, sw, sr, n = (wf.getnchannels(), wf.getsampwidth(),
                             wf.getframerate(), wf.getnframes())
            raw = wf.readframes(n)
        vals = _pcm_to_floats(raw, sw, ch)
        if sr != target_sr and sr > 0:
            step = sr / float(target_sr)
            vals = [vals[int(i * step)] for i in range(int(len(vals) / step))]
        return vals, target_sr
    ff = shutil.which("ffmpeg")
    if not ff:
        raise RuntimeError("读 %s 需要 ffmpeg，或先转成 16k 单声道 wav"
                           % os.path.basename(path))
    import subprocess
    cmd = [ff, "-v", "quiet", "-i", path, "-f", "s16le", "-ac", "1",
           "-ar", str(target_sr), "-"]
    out = subprocess.run(cmd, capture_output=True, timeout=120)
    if out.returncode != 0 or not out.stdout:
        raise RuntimeError("ffmpeg 解码失败：%s" % os.path.basename(path))
    return _pcm_to_floats(out.stdout, 2, 1), target_sr


def _rms_envelope(samples, sr, win=0.032, hop=0.016):
    w, h = max(1, int(sr * win)), max(1, int(sr * hop))
    env = []
    for i in range(0, max(1, len(samples) - w + 1), h):
        seg = samples[i:i + w]
        env.append(math.sqrt(sum(v * v for v in seg) / len(seg)))
    return env, h / float(sr)


def _frame_f0(seg, sr, fmin=60.0, fmax=400.0):
    """自相关估这一帧的基频；不可靠返回 0。"""
    n = len(seg)
    mean = sum(seg) / n
    seg = [v - mean for v in seg]
    e0 = sum(v * v for v in seg)
    if e0 <= 1e-9:
        return 0.0
    lo, hi = int(sr / fmax), min(int(sr / fmin), n - 2)
    best, best_lag = 0.0, 0
    prev = None
    for lag in range(max(2, lo), hi + 1):
        s = 0.0
        for i in range(0, n - lag):
            s += seg[i] * seg[i + lag]
        r = s / e0
        if prev is not None and prev[1] > r and prev[1] > 0.32 and prev[1] > best:
            best, best_lag = prev[1], prev[0]
        prev = (lag, r)
    if not best_lag:
        return 0.0
    return sr / float(best_lag)


def _rate_from_env(env, hop_s):
    """用包络自相关找音节周期（0.10–0.55 秒），比数峰稳。"""
    if len(env) < 8:
        return 0.0
    mean = sum(env) / len(env)
    x = [v - mean for v in env]
    e0 = sum(v * v for v in x)
    if e0 <= 1e-12:
        return 0.0
    lo = max(2, int(0.10 / hop_s))
    hi = min(len(x) - 2, int(0.55 / hop_s))
    best, best_lag = 0.0, 0
    for lag in range(lo, hi + 1):
        s = 0.0
        for i in range(len(x) - lag):
            s += x[i] * x[i + lag]
        r = s / e0
        if r > best:
            best, best_lag = r, lag
    if best_lag and best >= 0.2:
        return 1.0 / (best_lag * hop_s)
    # 兜底：数峰，强制 0.18 秒不应期
    peak = max(env)
    thr = peak * 0.25
    n, last = 0, -99
    for i in range(1, len(env) - 1):
        if env[i] >= thr and env[i] > env[i - 1] and env[i] >= env[i + 1]:
            if (i - last) * hop_s >= 0.18:
                n += 1
                last = i
    voiced = sum(1 for v in env if v >= peak * 0.2) * hop_s
    return n / voiced if voiced > 0 else 0.0


def analyze_voice_sample(path, max_seconds=30.0):
    """量一段试听：基频中位数、语速（音节/秒）、过零率、响度。"""
    samples, sr = read_audio_mono(path)
    if len(samples) > sr * max_seconds:
        samples = samples[:int(sr * 0.5)] + samples[-int(sr * (max_seconds - 0.5)):]
    env, hop_s = _rms_envelope(samples, sr)
    if not env:
        raise RuntimeError("音频是空的")
    peak = max(env)
    if peak <= 1e-4:
        raise RuntimeError("音频几乎没有声音")
    # 平滑一下再数音节峰，避免谐波抖动把语速数成两倍
    smooth = []
    half = 2
    for i in range(len(env)):
        seg = env[max(0, i - half):i + half + 1]
        smooth.append(sum(seg) / len(seg))
    env = smooth
    peak = max(env)
    thr = max(peak * 0.2, 0.003)
    voiced_idx = [i for i, v in enumerate(env) if v >= thr]
    if len(voiced_idx) < 5:
        raise RuntimeError("检测不到说话声")
    # 基频：取能量较高的帧，最多 240 帧
    cand = sorted(voiced_idx, key=lambda i: -env[i])[:240]
    win = int(sr * 0.04)
    f0s = []
    for i in sorted(cand):
        start = int(i * hop_s * sr)
        seg = samples[start:start + win]
        if len(seg) < win:
            continue
        f = _frame_f0(seg, sr)
        if f:
            f0s.append(f)
    if not f0s:
        raise RuntimeError("估不出音高（可能是气声/噪声）")
    f0s.sort()
    f0 = f0s[len(f0s) // 2]
    # 语速：包络的局部峰（平滑后），间隔至少 0.13 秒
    peaks, last = 0, -99
    for i in range(1, len(env) - 1):
        if env[i] >= thr and env[i] > env[i - 1] and env[i] >= env[i + 1]:
            if (i - last) * hop_s >= 0.13:
                peaks += 1
                last = i
    voiced_s = len(voiced_idx) * hop_s
    rate = _rate_from_env(env, hop_s)
    if rate <= 0:
        rate = peaks / voiced_s if voiced_s > 0 else 0.0
    # 过零率（亮度）
    zc = sum(1 for a, b in zip(samples, samples[1:]) if (a < 0) != (b < 0))
    zcr = zc / float(max(1, len(samples)))
    return {"f0": round(f0, 1), "rate": round(rate, 2), "zcr": round(zcr, 4),
            "seconds": round(len(samples) / float(sr), 1),
            "voiced_ratio": round(len(voiced_idx) * hop_s / max(0.01, len(samples) / float(sr)), 2)}


def describe_metrics(m, gender=""):
    """把测量值翻成 App 里那种描述。

    音高定性别与年龄感，语速定气质；配置里写了性别时以它为准分男女两种说法，
    避免 160–190Hz 这段男女重叠区把男声叫成女声。
    """
    f0, rate = m["f0"], m["rate"]
    male = gender == "1" or (not gender and f0 < 160)
    if male:
        if f0 < 105:
            return "沉稳大叔" if rate < 3.8 else "低沉男声"
        if f0 < 130:
            if rate < 3.8:
                return "磁性男声"
            return "成熟大叔" if rate < 5.0 else "爽朗男声"
        if f0 < 160:
            if rate < 4.0:
                return "文艺少年"
            return "清朗男声" if rate < 5.2 else "阳光男声"
        return "儒雅男声" if rate < 5.0 else ("清亮男声" if rate < 6.2 else "阳光男声")
    if f0 < 150:
        return "温柔淑女" if rate < 4.2 else "知性女声"
    if f0 < 190:
        return "温柔淑女" if rate < 4.0 else ("知性女声" if rate < 5.2 else "干练女声")
    if f0 < 225:
        return "甜美女声" if rate < 4.0 else ("清甜女声" if rate < 5.2 else "活泼女声")
    return "软萌萝莉" if rate > 5.0 else "少女音"


def _gender_of_f0(f0):
    if f0 < 150:
        return "1"
    if f0 >= 175:
        return "0"
    return ""


def _sample_index(folder):
    """folder 里以代号或名称命名的音频 → {小写词干: 路径}。"""
    idx = {}
    if not folder or not os.path.isdir(folder):
        return idx
    for fn in sorted(os.listdir(folder)):
        p = os.path.join(folder, fn)
        if not os.path.isfile(p) or os.path.splitext(fn)[1].lower() not in SAMPLE_EXTS:
            continue
        idx.setdefault(os.path.splitext(fn)[0].strip().lower(), p)
    return idx


def suggest_sample_descriptions(scan, folder):
    """按试听样本测量，给每个音色出建议；返回 [(item, metrics, 建议, 说明)]。"""
    idx = _sample_index(folder)
    out = []
    for it in scan.get("items", []):
        if not it.get("has_speaker") or not it.get("code"):
            continue
        p = idx.get(it["code"].strip().lower()) or idx.get((it.get("name") or "").strip().lower())
        if not p:
            continue
        note = ""
        try:
            m = analyze_voice_sample(p)
        except Exception as ex:
            out.append((it, None, "", "读不了：%s" % ex))
            continue
        guess = describe_metrics(m, it.get("gender") or "")
        g = it.get("gender") or ""
        g_f0 = _gender_of_f0(m["f0"])
        if g == "1" and m["f0"] >= 215:
            note = "音高偏高，更像女声，与配置的男性不一致"
        elif g == "0" and m["f0"] <= 120:
            note = "音高偏低，更像男声，与配置的女性不一致"
        elif g and g_f0 and g != g_f0:
            note = "音高落在男女重叠区，按配置的性别取词"
        by_name = guess_description(it.get("name"), g, it.get("engine"), it.get("code"))
        if by_name and by_name != guess:
            note = ("名称像「%s」，按试听取「%s」" % (by_name, guess)
                    + ("；" + note if note else ""))
        out.append((it, m, guess, note))
    return out


def apply_descriptions(path, mapping, overwrite=False):
    """mapping: {key: desc}，逐个写 desc（默认不覆盖已有描述），写前备份。"""
    entry, text = _read_zip_config(path)
    parsed = parse_config(text)
    cur = text
    done = []
    for eng in parsed["engines"]:
        for blk in eng["blocks"]:
            code = _clean_val(blk["fields"].get("code", {}).get("value"))
            if not code:
                continue
            key = "%s\u001f%s" % (eng["name"], code)
            if key not in mapping:
                continue
            desc = _clean_val(blk["fields"].get("desc", {}).get("value"))
            if desc and not overwrite:
                continue
            cur, _n = update_speaker_config(cur, eng["name"], code, {"desc": mapping[key]})
            done.append({"engine": eng["name"], "code": code, "guess": mapping[key]})
    if done:
        backup_file(path)
        _rewrite_entry(path, entry, cur.encode("utf-8"))
    return done


def restore_backup(path):
    bak = path + ".bak"
    if not os.path.exists(bak):
        raise FileNotFoundError("没有找到备份文件：%s" % bak)
    shutil.copy2(bak, path)
    return path


# --------------------------------------------------------------------------
# 体检：判断包为什么导不进 MultiTTS，并修掉能修的
# --------------------------------------------------------------------------

ONLINE_ENGINES = {"bdotts", "edgetts", "mstrans", "peiyinya", "xfpeiyin",
                  "http_sougou", "http_aispeech", "http_gstudios", "http_yx520"}
JUNK_BASENAMES = {"thumbs.db", ".ds_store", "desktop.ini"}


def _zip_info_name(info):
    """返回 (真实文件名, 编码是否正常)。没有 UTF-8 标记的中文名会被解成 cp437 乱码。"""
    name = info.filename
    if info.flag_bits & 0x800:
        return name, True
    try:
        name.encode("ascii")
        return name, True
    except UnicodeEncodeError:
        pass
    try:
        return name.encode("cp437").decode("gbk"), False
    except Exception:
        return name, False


def _is_junk_entry(rel):
    parts = [p for p in rel.split("/") if p]
    if not parts:
        return False
    if "__MACOSX" in parts:
        return True
    base = parts[-1].lower()
    return base in JUNK_BASENAMES or base.startswith("._")


def _engine_codes_of_engines_yaml(text):
    codes = []
    if not text:
        return codes
    for line in text.splitlines():
        m = re.match(r"^\s*(?:-\s*)?code\s*:\s*(.+?)\s*$", line)
        if m:
            codes.append(_unquote(m.group(1)).strip())
    return [c for c in codes if c]


def _parse_engines_text(text):
    """解析 engines.yaml：engines: 下面每个 - code: xxx 一条。"""
    engines = []
    cur = None
    for i, raw in enumerate(text.splitlines(keepends=True)):
        probe = raw.rstrip("\r\n")
        m = re.match(r"^\s*-\s*code\s*:\s*(.*)$", probe)
        if m:
            cur = {"code": _unquote(m.group(1)).strip(), "name": "",
                   "code_line": i, "name_line": None, "fields": {}}
            engines.append(cur)
            continue
        if cur is None:
            continue
        m2 = re.match(r"^(\s+)([A-Za-z0-9_]+)\s*:\s*(.*)$", probe)
        if not m2:
            continue
        key, val = m2.group(2), _unquote(m2.group(3).strip())
        cur["fields"][key] = val
        if key == "name":
            cur["name"] = val
            cur["name_line"] = i
    return engines


def read_engines_yaml(path):
    """返回 {"entry", "text", "engines":[{code,name,code_line,name_line,fields}]}"""
    try:
        with zipfile.ZipFile(path) as z:
            for n in z.namelist():
                if "/" not in n and n.lower() in ("engines.yaml", "engines.yml"):
                    raw = z.read(n)
                    try:
                        text = raw.decode("utf-8-sig")
                    except UnicodeDecodeError:
                        text = raw.decode("gb18030", errors="replace")
                    return {"entry": n, "text": text, "engines": _parse_engines_text(text)}
    except Exception:
        pass
    return {"entry": None, "text": None, "engines": []}


def engine_labels(path):
    """{引擎代码: 标签显示名}——App 顶部页签上的文字就是这个 name。"""
    return {e["code"]: e["name"] for e in read_engines_yaml(path)["engines"] if e["code"]}


def update_engine_label(src, code, new_name):
    """改 engines.yaml 里某个引擎的 name（App 标签文字）；没有这个引擎就补一条。"""
    new_name = (new_name or "").strip()
    if not new_name:
        raise ValueError("标签名不能为空")
    if not re.fullmatch(r"[A-Za-z0-9_\-\.]+", code or ""):
        raise ValueError("引擎代码只能用字母、数字、下划线、短横线、点")
    meta = read_engines_yaml(src)
    text = meta["text"]
    if text is None:
        text = ("!!org.nobody.multitts.tts.engine.EngineConfig\nengines:\n"
                "- code: %s\n  name: %s\n" % (code, format_scalar(new_name)))
        _rewrite_entry(src, "engines.yaml", text.encode("utf-8"))
        return {"added": True, "entry": "engines.yaml"}

    engines = _parse_engines_text(text)
    tgt = next((e for e in engines if e["code"] == code), None)
    lines = text.splitlines(keepends=True)
    eol = "\r\n" if any(l.endswith("\r\n") for l in lines) else "\n"
    if tgt is None:
        if lines and not lines[-1].endswith(("\n", "\r")):
            lines[-1] = lines[-1] + eol
        lines.append("- code: %s%s" % (code, eol))
        lines.append("  name: %s%s" % (format_scalar(new_name), eol))
    elif tgt["name_line"] is not None:
        old = lines[tgt["name_line"]]
        indent = old[:len(old) - len(old.lstrip())]
        lines[tgt["name_line"]] = "%sname: %s%s" % (
            indent, format_scalar(new_name), _line_eol(old))
    else:
        old = lines[tgt["code_line"]]
        lines.insert(tgt["code_line"] + 1,
                     "  name: %s%s" % (format_scalar(new_name), _line_eol(old)))
    _rewrite_entry(src, meta["entry"], "".join(lines).encode("utf-8"))
    return {"added": tgt is None, "entry": meta["entry"]}


def _engine_labels_text(text, mapping):
    """纯文本改写 engines.yaml 的 name；返回 (新文本, 改动数, 新增数)。"""
    clean = {}
    for code, name in (mapping or {}).items():
        name = (name or "").strip()
        if not name:
            continue
        if not re.fullmatch(r"[A-Za-z0-9_\-\.]+", code or ""):
            raise ValueError("引擎代码只能用字母、数字、下划线、短横线、点")
        clean[code] = name
    if not clean:
        return text, 0, 0
    if text is None:
        text = ("!!org.nobody.multitts.tts.engine.EngineConfig\nengines:\n"
                + "".join("- code: %s\n  name: %s\n" % (c, format_scalar(n))
                          for c, n in clean.items()))
        return text, 0, len(clean)
    engines = _parse_engines_text(text)
    lines = text.splitlines(keepends=True)
    eol = "\r\n" if any(l.endswith("\r\n") for l in lines) else "\n"
    by_code = {e["code"]: e for e in engines}
    added = 0
    for code, name in clean.items():
        tgt = by_code.get(code)
        if tgt is None:
            if lines and not lines[-1].endswith(("\n", "\r")):
                lines[-1] = lines[-1] + eol
            lines.append("- code: %s%s" % (code, eol))
            lines.append("  name: %s%s" % (format_scalar(name), eol))
            added += 1
        elif tgt["name_line"] is not None:
            old = lines[tgt["name_line"]]
            indent = old[:len(old) - len(old.lstrip())]
            lines[tgt["name_line"]] = "%sname: %s%s" % (
                indent, format_scalar(name), _line_eol(old))
        else:
            old = lines[tgt["code_line"]]
            lines.insert(tgt["code_line"] + 1,
                         "  name: %s%s" % (format_scalar(name), _line_eol(old)))
    return "".join(lines), len(clean) - added, added


def update_engine_labels(src, mapping):
    """一次改写多个引擎的标签名：mapping = {引擎代码: 新名字}。

    只重写一次 engines.yaml，避免每个标签都把整包复制一遍。
    """
    clean = {}
    for code, name in (mapping or {}).items():
        name = (name or "").strip()
        if not name:
            continue
        if not re.fullmatch(r"[A-Za-z0-9_\-\.]+", code or ""):
            raise ValueError("引擎代码只能用字母、数字、下划线、短横线、点")
        clean[code] = name
    if not clean:
        return {"changed": 0}
    meta = read_engines_yaml(src)
    text = meta["text"]
    if text is None:
        text = ("!!org.nobody.multitts.tts.engine.EngineConfig\nengines:\n"
                + "".join("- code: %s\n  name: %s\n" % (c, format_scalar(n))
                          for c, n in clean.items()))
        _rewrite_entry(src, "engines.yaml", text.encode("utf-8"))
        return {"changed": len(clean), "added": len(clean), "entry": "engines.yaml"}

    engines = _parse_engines_text(text)
    lines = text.splitlines(keepends=True)
    eol = "\r\n" if any(l.endswith("\r\n") for l in lines) else "\n"
    by_code = {e["code"]: e for e in engines}
    added = 0
    for code, name in clean.items():
        tgt = by_code.get(code)
        if tgt is None:
            if lines and not lines[-1].endswith(("\n", "\r")):
                lines[-1] = lines[-1] + eol
            lines.append("- code: %s%s" % (code, eol))
            lines.append("  name: %s%s" % (format_scalar(name), eol))
            added += 1
        elif tgt["name_line"] is not None:
            old = lines[tgt["name_line"]]
            indent = old[:len(old) - len(old.lstrip())]
            lines[tgt["name_line"]] = "%sname: %s%s" % (
                indent, format_scalar(name), _line_eol(old))
        else:
            old = lines[tgt["code_line"]]
            lines.insert(tgt["code_line"] + 1,
                         "  name: %s%s" % (format_scalar(name), _line_eol(old)))
    _rewrite_entry(src, meta["entry"], "".join(lines).encode("utf-8"))
    return {"changed": len(clean) - added, "added": added, "entry": meta["entry"]}


def _attach_engine_labels(result):
    labels = result.get("engine_labels") or {}
    pack_name = os.path.basename(result.get("path") or "")
    for it in result.get("items", []):
        it["engine_label"] = labels.get(it.get("engine") or "", "")
        if pack_name:
            it.setdefault("pack", pack_name)
    return result


def _model_voice_codes(rels):
    """<引擎>/acoustic/<代号>.<模型后缀> 里能直接补成音色的代号。"""
    out = {}
    for r in rels:
        parts = r.split("/")
        if len(parts) < 3 or parts[1].lower() != "acoustic":
            continue
        if parts[0] not in AUTOFILL_ENGINES:
            continue
        base = parts[-1]
        if not base.lower().endswith(MODEL_SUFFIXES):
            continue
        stem = _strip_model_suffix(base)
        if not stem or stem.lower() in NONVOICE_STEMS or stem.lower().startswith("dict"):
            continue
        out.setdefault(parts[0], set()).add(stem)
    return {e: sorted(v) for e, v in out.items()}


def plan_autofill(rels):
    """config 里一条音色都没有时，按 acoustic 模型补一份配置；没得补返回 None。"""
    groups = _model_voice_codes(rels)
    if not groups:
        return None
    avatars = set()
    for r in rels:
        parts = r.split("/")
        if len(parts) >= 3 and parts[1].lower() == "avatar":
            avatars.add(parts[-1].lower())
    lines, engines, total = [], [], 0
    for engine in sorted(groups):
        codes = groups[engine]
        lines.append("%s:\n" % engine)
        engines.append(engine)
        total += len(codes)
        rate = AUTOFILL_RATE.get(engine, "16000")
        for code in codes:
            preset = SOUGOU_PRESETS.get(code) if engine == "sougou" else None
            if preset:
                name, desc, gender, speed, volume, avatar = preset
            else:
                name, gender, speed, volume = code, "0", "1.0", "1.0"
                desc, avatar = None, code + ".png"
            if not avatar or avatar.lower() not in avatars:
                avatar = None
            lines.append("- !!org.nobody.multitts.tts.speaker.Speaker\n")
            lines.append("  avatar: %s\n" % (avatar or "null"))
            lines.append("  code: %s\n" % code)
            lines.append("  desc: %s\n" % (desc or "null"))
            lines.append("  extendUI: null\n")
            lines.append("  gender: %s\n" % gender)
            lines.append("  locale: zh-CN\n")
            lines.append("  name: %s\n" % name)
            lines.append("  note: null\n")
            lines.append("  param: null\n")
            lines.append("  pitch: 1.0\n")
            lines.append("  sampleRate: %s\n" % rate)
            lines.append("  speed: %s\n" % speed)
            lines.append("  type: 0\n")
            lines.append("  volume: %s\n" % volume)
    return {"config": "".join(lines), "engines": engines, "count": total}


def _new_engines_text(engines):
    """没有 engines.yaml 时，生成一份最小可用的引擎声明。"""
    out = ["!!org.nobody.multitts.tts.engine.EngineConfig\n", "engines:\n"]
    for e in engines:
        out.append("- code: %s\n  header: ''\n  name: %s\n  note: null\n"
                   "  type: ''\n  url: ''\n" % (e, AUTOFILL_ENGINES.get(e, e)))
    return "".join(out)


def diagnose_pack(path, deep=True):
    """体检一个包，返回问题清单。level: error=基本导不进 / warn=可能出错 / info=提醒。"""
    res = {"path": path, "items": [], "errors": 0, "warns": 0,
           "fixable": 0, "zip_ok": False, "voice_count": 0, "engine_count": 0}

    def add(level, code, title, detail, fix=False):
        res["items"].append({"level": level, "code": code, "title": title,
                             "detail": detail, "fixable": bool(fix)})

    try:
        z = zipfile.ZipFile(path)
    except Exception as e:
        add("error", "broken_zip", "压缩包打不开",
            "文件损坏或不是 zip，MultiTTS 一定导入失败：%s" % e)
        res["errors"] += 1
        return res
    res["zip_ok"] = True

    try:
        infos = [i for i in z.infolist() if not i.filename.endswith("/")]
    except Exception as e:
        add("error", "broken_zip", "压缩包读取失败", str(e))
        res["errors"] += 1
        z.close()
        return res

    if not infos:
        add("error", "empty_zip", "包里一个文件都没有", "空包无法导入")
        res["errors"] += 1
        z.close()
        return res

    encrypted = [i.filename for i in infos if i.flag_bits & 0x1]
    if encrypted:
        add("error", "encrypted", "压缩包有密码",
            "MultiTTS 不能解有密码的包，请先解压再重新压缩（%d 个文件加密）" % len(encrypted))
        res["errors"] += 1

    decoded = []
    bad_names = []
    for i in infos:
        nm, ok = _zip_info_name(i)
        decoded.append((i, nm.replace("\\", "/"), ok))
        if not ok:
            bad_names.append(i.filename)
    if bad_names:
        add("error", "name_encoding", "有 %d 个文件名不是 UTF-8" % len(bad_names),
            "安卓端会解成乱码文件夹，模型找不到音色：%s%s" % (
                "、".join(bad_names[:3]), " …" if len(bad_names) > 3 else ""), fix=True)

    backslash = [nm for _, nm, _ in decoded if "\\" in nm]
    if backslash:
        add("error", "backslash_name", "有 %d 个路径用了反斜杠 \\" % len(backslash),
            "安卓只认 /，这类文件会变成怪名字：%s" % backslash[0], fix=True)

    junk = [nm for _, nm, _ in decoded if _is_junk_entry(nm)]
    if junk:
        add("info", "junk_files", "包里有 %d 个系统垃圾文件" % len(junk),
            "__MACOSX / .DS_Store 之类，删掉更干净", fix=True)

    names = [nm for _, nm, _ in decoded]
    root_cfg = [n for n in names if "/" not in n and n.lower() in ("config.yaml", "config.yml")]
    prefix = ""
    if not root_cfg:
        tops = {n.split("/")[0] for n in names}
        if len(tops) == 1 and all("/" in n for n in names):
            prefix = tops.pop() + "/"
            add("error", "nested_dir", "整个包多套了一层目录",
                "解压后是「%s/...」，MultiTTS 在根目录找不到 config.yaml，会导入失败"
                % prefix.rstrip("/"), fix=True)

    rels = [nm[len(prefix):] if nm.startswith(prefix) else nm for nm in names]
    cfg_entry = None
    for i, nm, ok in decoded:
        rel = nm[len(prefix):] if nm.startswith(prefix) else nm
        if rel.lower() in ("config.yaml", "config.yml"):
            cfg_entry = (i, rel)
            break

    models = {}
    avatar_bases = set()
    zero_files = 0
    for (i, nm, ok), rel in zip(decoded, rels):
        if _is_junk_entry(rel):
            continue
        if i.file_size == 0:
            zero_files += 1
        parts = rel.split("/")
        if len(parts) < 2:
            continue
        if len(parts) >= 3 and parts[-2].lower() == "avatar":
            avatar_bases.add(parts[-1].lower())
            continue
        if parts[-1].lower().endswith((".yaml", ".yml", ".txt", ".md", ".json", ".ini", ".log")):
            continue
        stem = _strip_model_suffix(parts[-1]).lower()
        if not stem or stem in NONVOICE_STEMS or stem.startswith("dict"):
            continue
        models.setdefault((parts[0], stem), []).append(rel)

    cfg_text = None
    if cfg_entry is None:
        if models:
            add("error", "no_config", "根目录没有 config.yaml",
                "包里有 %d 个模型文件但没有配置，MultiTTS 列表会是空的（无法自动补配置）"
                % len(models))
        else:
            add("error", "no_config", "根目录没有 config.yaml", "既没有配置也没有模型文件")
        res["errors"] += 1
    else:
        i, rel = cfg_entry
        raw = z.read(i)
        try:
            cfg_text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            try:
                cfg_text = raw.decode("gb18030")
                add("error", "config_encoding", "config.yaml 不是 UTF-8",
                    "App 按 UTF-8 读，遇到 GBK 会解析失败，整包音色都导不进来", fix=True)
            except Exception:
                cfg_text = None
                add("error", "config_encoding", "config.yaml 编码无法识别",
                    "既不是 UTF-8 也不是 GBK，无法解析")
                res["errors"] += 1

    if cfg_text is None:
        z.close()
        res["errors"] = sum(1 for x in res["items"] if x["level"] == "error")
        res["warns"] = sum(1 for x in res["items"] if x["level"] == "warn")
        res["fixable"] = sum(1 for x in res["items"] if x["fixable"])
        return res

    parsed = parse_config(cfg_text)
    res["engine_count"] = len(parsed["engines"])
    blocks = []
    for eng in parsed["engines"]:
        for blk in eng["blocks"]:
            blocks.append((eng["name"], blk))
    res["voice_count"] = len(blocks)

    if not blocks:
        plan = plan_autofill(rels)
        if plan:
            add("error", "no_voices_autofill",
                "config.yaml 里没有音色条目，但包里有 %d 个可用模型" % plan["count"],
                "App 读到空列表，导入会失败。可以按 %s/acoustic 下的模型自动补出 %d 条音色"
                "并登记标签页 %s" % (plan["engines"][0], plan["count"],
                                   "、".join(plan["engines"])), fix=True)
        elif models:
            add("warn", "no_voices", "config.yaml 里没有音色条目",
                "只有占位内容（比如一行 bdetts:），App 里不会出现这些音色，需要手动补条目")
        else:
            add("warn", "no_voices", "config.yaml 里没有音色条目", "包里也没有模型文件")

    seen_codes = {}
    no_code = []
    bad_gender = []
    bad_type = []
    miss_avatar = []
    weird_code = []
    rel_lower = {r.lower() for r in rels}
    for engine, blk in blocks:
        code = _clean_val(blk["fields"].get("code", {}).get("value"))
        if not code:
            no_code.append(engine)
            continue
        if not re.fullmatch(r"[A-Za-z0-9_\-\.]+", code):
            weird_code.append("%s/%s" % (engine, code))
        key = (engine, code.lower())
        if key in seen_codes:
            seen_codes[key].append(code)
        else:
            seen_codes[key] = [code]
        g = _clean_val(blk["fields"].get("gender", {}).get("value"))
        if g and not re.fullmatch(r"\d+", g):
            bad_gender.append("%s/%s=%s" % (engine, code, g))
        t = _clean_val(blk["fields"].get("type", {}).get("value"))
        if t and not re.fullmatch(r"\d+", t):
            bad_type.append("%s/%s=%s" % (engine, code, t))
        av = _clean_avatar_name(blk["fields"].get("avatar", {}).get("value"))
        if av:
            ok = (("%s/avatar/%s" % (engine, av)).lower() in rel_lower
                  or ("%s/%s" % (engine, av)).lower() in rel_lower
                  or av.lower() in avatar_bases)
            if not ok:
                miss_avatar.append("%s/%s → %s" % (engine, code, av))

    if no_code:
        add("error", "no_code", "有 %d 个音色没写 code" % len(no_code),
            "没有代号就找不到模型、列表里也是空项：%s" % "、".join(no_code[:4]))
    if weird_code:
        add("warn", "weird_code", "有 %d 个代号含空格或特殊字符" % len(weird_code),
            "建议只用字母数字下划线：%s" % "、".join(weird_code[:4]))
    dups = [v for v in seen_codes.values() if len(v) > 1]
    if dups:
        add("warn", "dup_code", "同一个标签页里有 %d 组重复代号" % len(dups),
            "App 里会互相覆盖，只能手动改：%s" % "、".join(d[0] for d in dups[:4]))
    if bad_gender:
        add("warn", "bad_gender", "有 %d 个性别值不合法" % len(bad_gender),
            "只能是 0（女）/1（男）：%s" % "、".join(bad_gender[:4]), fix=True)
    if bad_type:
        add("warn", "bad_type", "有 %d 个类型值不合法" % len(bad_type),
            "只能是 0 离线 / 1 在线 / 2 其它：%s" % "、".join(bad_type[:4]), fix=True)
    if miss_avatar:
        add("warn", "avatar_missing", "有 %d 个头像指向不存在的文件" % len(miss_avatar),
            "App 里头像会是空白：%s" % "、".join(miss_avatar[:3]), fix=True)

    # 标准布局：模型目录名就是代号（<引擎>/<代号>/、<引擎>/<厂商>/<代号>_streaming/）
    for rel in rels:
        parts = rel.split("/")
        for seg in parts[1:-1]:
            key = seg.lower()
            for suf in ("_streaming", "-streaming", "_stream"):
                if key.endswith(suf):
                    key = key[:len(key) - len(suf)]
                    break
            models.setdefault((parts[0], key), [])

    per_engine = {}
    for engine, blk in blocks:
        code = _clean_val(blk["fields"].get("code", {}).get("value")).lower()
        if not code:
            continue
        t = _clean_val(blk["fields"].get("type", {}).get("value")) or "0"
        rec = per_engine.setdefault(engine, {"n": 0, "ok": 0, "online": 0, "miss": []})
        rec["n"] += 1
        if t == "1" or engine in ONLINE_ENGINES or engine.startswith("http_"):
            rec["online"] += 1
            continue
        if (engine, code) in models:
            rec["ok"] += 1
        else:
            base = re.sub(r"[-_](md|hd|pro|plus)$", "", code)
            if base != code and (engine, base) in models:
                rec["ok"] += 1
            else:
                rec["miss"].append(code)
    for engine, rec in per_engine.items():
        if rec["online"] == rec["n"]:
            continue
        if rec["ok"] == 0:
            add("info", "engine_no_model", "标签页 %s 的音色都没有模型文件" % engine,
                "%d 个音色在 App 里会没声音；如果这是“配置合集”包可以忽略" % rec["n"])
        elif rec["miss"]:
            add("warn", "voice_no_model", "标签页 %s 有 %d 个音色缺模型" % (engine, len(rec["miss"])),
                "这些音色点了没声音：%s%s" % ("、".join(rec["miss"][:5]),
                                            " …" if len(rec["miss"]) > 5 else ""))

    eng_entry = None
    for i, nm, ok in decoded:
        rel = nm[len(prefix):] if nm.startswith(prefix) else nm
        if rel.lower() in ("engines.yaml", "engines.yml"):
            eng_entry = (i, rel)
            break
    if eng_entry is not None:
        try:
            etext = z.read(eng_entry[0]).decode("utf-8-sig")
        except Exception:
            etext = None
        codes = _engine_codes_of_engines_yaml(etext)
        cfg_engines = [e["name"] for e in parsed["engines"]]
        missing = [e for e in cfg_engines if e not in codes]
        if missing:
            add("error", "engine_not_registered",
                "config 里的标签页没在 engines.yaml 注册：%s" % "、".join(missing[:5]),
                "App 找不到这个标签页，整段音色都会显示不出来", fix=True)
        if etext and any(k in etext.lower() for k in ("你的密钥", "your_key", "your-key",
                                                      "your_api_key", "api_key_here")):
            add("warn", "engine_key_placeholder",
                "在线标签页的 URL 里还是示例密钥（你的密钥）",
                "能导入、列表也能显示，但试听会请求失败；先把 engines.yaml 里的 key 换成真实值")
    else:
        if parsed["engines"]:
            add("info", "no_engines_yaml", "包内没有 engines.yaml",
                "App 会用内置标签页表；只有自己新造的标签名才会失效")

    if zero_files:
        add("info", "zero_files", "有 %d 个 0 字节文件" % zero_files, "通常是压缩时产生的空文件")

    if deep and not encrypted:
        total = sum(i.file_size for i in infos)
        if total <= 300 * 1024 * 1024:
            import zlib
            bad = None
            err = None
            for i in infos:
                try:
                    if zlib.crc32(z.read(i)) & 0xffffffff != i.CRC:
                        bad = i.filename
                        break
                except Exception as e:
                    err = "%s：%s" % (i.filename, e)
                    bad = i.filename
                    break
            if bad:
                add("error", "broken_entry", "压缩包里有损坏文件",
                    "%s 解不开或校验失败%s，重新解压/重新打包这个包" % (
                        bad, "（%s）" % err if err else ""))
        else:
            add("info", "crc_skipped", "包太大，跳过完整性校验",
                "解压后 %.1f GB，CRC 校验太慢" % (total / 1024.0 / 1024.0 / 1024.0))

    z.close()
    res["errors"] = sum(1 for x in res["items"] if x["level"] == "error")
    res["warns"] = sum(1 for x in res["items"] if x["level"] == "warn")
    res["fixable"] = sum(1 for x in res["items"] if x["fixable"])
    return res


def _unique_output(path):
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    n = 2
    while os.path.exists("%s(%d)%s" % (base, n, ext)):
        n += 1
    return "%s(%d)%s" % (base, n, ext)


def safe_file_part(text, fallback="音色", limit=60):
    """把音色名/引擎名变成 Windows 合法文件名片段。"""
    s = (text or "").strip()
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", s)
    s = re.sub(r"\s+", " ", s).strip(" .")
    if not s:
        s = fallback
    return s[:limit]


def extract_pack_stem(item, alias=""):
    """单音色包文件名：引擎_名称_代号，不再沿用原包名。"""
    eng = item.get("engine_label") or item.get("engine") or "语音"
    code = (item.get("code") or "").strip() or "音色"
    name = (alias or item.get("name") or "").strip()
    parts = [safe_file_part(eng, "语音")]
    if name and name.lower() != code.lower():
        parts.append(safe_file_part(name, "音色"))
    parts.append(safe_file_part(code, "音色"))
    return "_".join(parts)


def repair_pack(src, dst=None):
    """
    按体检结果尽量修：多套的一层目录、GBK 文件名、反斜杠路径、非 UTF-8 的 config、
    垃圾文件、无效性别/类型、指向不存在文件头的头像、缺失的引擎注册。
    修复结果另存为新包，不动源包。返回 {"dst", "applied", "remaining"}。
    """
    if dst is None:
        base, ext = os.path.splitext(src)
        dst = _unique_output(base + "_修复" + ext)
    applied = []
    z = zipfile.ZipFile(src)
    try:
        infos = [i for i in z.infolist() if not i.filename.endswith("/")]
        decoded = []
        bad_names = 0
        for i in infos:
            nm, ok = _zip_info_name(i)
            nm = nm.replace("\\", "/")
            decoded.append((i, nm, ok))
            if not ok:
                bad_names += 1
        if bad_names:
            applied.append("修正 %d 个非 UTF-8 文件名的乱码" % bad_names)

        names = [nm for _, nm, _ in decoded]
        root_cfg = [n for n in names if "/" not in n and n.lower() in ("config.yaml", "config.yml")]
        prefix = ""
        if not root_cfg:
            tops = {n.split("/")[0] for n in names}
            if len(tops) == 1 and all("/" in n for n in names):
                prefix = tops.pop() + "/"
                applied.append("去掉多套的一层目录 %s" % prefix.rstrip("/"))

        rels = [nm[len(prefix):] if nm.startswith(prefix) else nm for _, nm, _ in decoded]

        junk = [r for r in rels if _is_junk_entry(r)]
        if junk:
            applied.append("删掉 %d 个系统垃圾文件" % len(junk))

        rel_set = {r.lower() for r in rels if not _is_junk_entry(r)}
        avatar_bases = set()
        for r in rels:
            parts = r.split("/")
            if len(parts) >= 3 and parts[-2].lower() == "avatar":
                avatar_bases.add(parts[-1].lower())

        cfg_idx = None
        for k, (i, nm, ok) in enumerate(decoded):
            rel = nm[len(prefix):] if nm.startswith(prefix) else nm
            if rel.lower() in ("config.yaml", "config.yml"):
                cfg_idx = k
                break

        cfg_text = None
        if cfg_idx is not None:
            raw = z.read(decoded[cfg_idx][0])
            try:
                cfg_text = raw.decode("utf-8-sig")
            except UnicodeDecodeError:
                try:
                    cfg_text = raw.decode("gb18030")
                    applied.append("config.yaml 从 GBK 转成 UTF-8")
                except Exception:
                    cfg_text = raw.decode("utf-8-sig", errors="ignore")
                    applied.append("config.yaml 编码异常，已尽力转成 UTF-8")

        if cfg_text is not None or cfg_idx is None:
            parsed0 = parse_config(cfg_text or "")
            if not any(e["blocks"] for e in parsed0["engines"]):
                plan = plan_autofill(rels)
                if plan:
                    cfg_text = plan["config"]
                    applied.append("按 %s/acoustic 的模型补出 %d 条音色（之前 config 是空占位）" % (
                        "、".join(plan["engines"]), plan["count"]))

        if cfg_text is not None:
            parsed = parse_config(cfg_text)
            edits = []
            fixed_gender = fixed_type = cleared_avatar = 0
            for eng in parsed["engines"]:
                for blk in eng["blocks"]:
                    f = blk["fields"]
                    meta = f.get("gender")
                    g = _clean_val(meta["value"]) if meta else ""
                    if g and not re.fullmatch(r"\d+", g):
                        edits.append((meta["start"], meta["end"], [
                            "%sgender: 0\n" % (" " * meta.get("indent", 2))]))
                        fixed_gender += 1
                    meta = f.get("type")
                    t = _clean_val(meta["value"]) if meta else ""
                    if t and not re.fullmatch(r"\d+", t):
                        edits.append((meta["start"], meta["end"], [
                            "%stype: 0\n" % (" " * meta.get("indent", 2))]))
                        fixed_type += 1
                    meta = f.get("avatar")
                    av = _clean_avatar_name(meta["value"]) if meta else ""
                    if av:
                        ok = (("%s/avatar/%s" % (eng["name"], av)).lower() in rel_set
                              or ("%s/%s" % (eng["name"], av)).lower() in rel_set
                              or av.lower() in avatar_bases)
                        if not ok:
                            edits.append((meta["start"], meta["end"], []))
                            cleared_avatar += 1
            if fixed_gender:
                applied.append("修正 %d 个非法性别值（改成 0）" % fixed_gender)
            if fixed_type:
                applied.append("修正 %d 个非法类型值（改成 0 离线）" % fixed_type)
            if cleared_avatar:
                applied.append("清掉 %d 个指向不存在文件的头像字段" % cleared_avatar)
            if edits:
                cfg_text = _apply_config_edits(cfg_text, edits, [])

        # 引擎注册：config 里有但 engines.yaml 没定义的，补进去
        eng_idx = None
        for k, (i, nm, ok) in enumerate(decoded):
            rel = nm[len(prefix):] if nm.startswith(prefix) else nm
            if rel.lower() in ("engines.yaml", "engines.yml"):
                eng_idx = k
                break
        eng_text = None
        if eng_idx is not None:
            try:
                eng_text = z.read(decoded[eng_idx][0]).decode("utf-8-sig")
            except Exception:
                try:
                    eng_text = z.read(decoded[eng_idx][0]).decode("gb18030")
                    applied.append("engines.yaml 从 GBK 转成 UTF-8")
                except Exception:
                    eng_text = None
        if cfg_text is not None:
            parsed = parse_config(cfg_text)
            if eng_text is None:
                eng_text = _new_engines_text([e["name"] for e in parsed["engines"]])
                applied.append("新建 engines.yaml，登记 %s" % "、".join(
                    AUTOFILL_ENGINES.get(e["name"], e["name"]) for e in parsed["engines"]))
            codes = set(_engine_codes_of_engines_yaml(eng_text))
            added = []
            for e in parsed["engines"]:
                if e["name"] not in codes:
                    eng_text += ("- code: %s\n  header: ''\n  name: %s\n  note: null\n"
                                 "  type: ''\n  url: ''\n" % (
                                     e["name"], AUTOFILL_ENGINES.get(e["name"], e["name"])))
                    added.append(e["name"])
            if added:
                applied.append("在 engines.yaml 补登记 %d 个标签页：%s" % (
                    len(added), "、".join(added[:5])))

        seen = set()
        tmp = dst + ".part"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for k, (i, nm, ok) in enumerate(decoded):
                rel = nm[len(prefix):] if nm.startswith(prefix) else nm
                if not rel or _is_junk_entry(rel):
                    continue
                if rel in seen:
                    continue
                seen.add(rel)
                if k == cfg_idx and cfg_text is not None:
                    data = cfg_text.encode("utf-8")
                elif k == eng_idx and eng_text is not None:
                    data = eng_text.encode("utf-8")
                else:
                    data = z.read(i)
                zout.writestr(rel, data)
            if cfg_idx is None and cfg_text is not None and "config.yaml" not in seen:
                zout.writestr("config.yaml", cfg_text.encode("utf-8"))
                seen.add("config.yaml")
            if eng_idx is None and eng_text is not None and "engines.yaml" not in seen:
                zout.writestr("engines.yaml", eng_text.encode("utf-8"))
                seen.add("engines.yaml")
    except Exception:
        try:
            if os.path.exists(dst + ".part"):
                os.remove(dst + ".part")
        except OSError:
            pass
        raise
    finally:
        z.close()
    os.replace(dst + ".part", dst)

    remaining = diagnose_pack(dst, deep=False)
    if not applied:
        applied.append("没有需要自动修的地方")
    return {"dst": dst, "applied": applied, "remaining": remaining}


# --------------------------------------------------------------------------
# 自检
# --------------------------------------------------------------------------

SELFTEST_CONFIG = """sougou:
- !!org.nobody.multitts.tts.speaker.Speaker
  avatar: aa.png
  code: aa
  desc: 甲音
  gender: 1
  name: 阿甲
  sampleRate: 16000
  speed: 1.0
  type: 0
  volume: 2.0
- !!org.nobody.multitts.tts.speaker.Speaker
  code: bb
  desc: 乙音
  gender: 0
  name: 阿乙
  sampleRate: 16000
  speed: 0.5
  type: 0
  volume: 3.0
msctts:
- !!org.nobody.multitts.tts.speaker.Speaker
  code: cc
  desc: 丙音
  gender: 0
  name: 阿丙
  sampleRate: 16000
  speed: 1.0
  type: 0
  volume: 1.0
"""


def self_test():
    import random
    import tempfile

    ok = True

    def check(cond, msg):
        nonlocal ok
        print(("PASS  " if cond else "FAIL  ") + msg)
        if not cond:
            ok = False

    def png_bytes(w, h, rgb):
        import struct
        import zlib
        raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))

        def chunk(t, d):
            return (struct.pack(">I", len(d)) + t + d
                    + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF))
        ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
        return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr)
                + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))

    tmp = tempfile.mkdtemp(prefix="mtpk_selftest_")
    # 名称库：常用音色、跨平台同名歧义、平台内代号优先
    check(len(NAME_LIB.entries) > 100, "名称库已加载（%d 条）" % len(NAME_LIB.entries))
    check(NAME_LIB.lookup("XiaoXiao") == "晓晓", "XiaoXiao 自动转成 晓晓")
    check(NAME_LIB.lookup("XiaoYan", "x_xiaoyan", "讯飞") == "小燕",
          "讯飞的 XiaoYan 转成 小燕")
    check(NAME_LIB.lookup("XiaoYan", "zh-CN-XiaoyanNeural", "微软") == "晓颜",
          "微软的 XiaoYan 转成 晓颜")
    check(NAME_LIB.lookup("XiaoYan") is None, "跨平台有歧义的 XiaoYan 不硬猜")
    check(platform_from_engine("msctts", "讯飞") == "讯飞", "msctts 识别为讯飞平台")
    check(platform_from_engine("sougou", "") == "搜狗", "sougou 识别为搜狗平台")
    check(NAME_LIB.lookup("yujie", "xiyue", "sougou") == "御姐音",
          "搜狗代号 xiyue 优先转成 御姐音")
    check(platform_from_engine("bdetts", "") == "百度", "bdetts 识别为百度平台")
    check(NAME_LIB.lookup("f7", "f7", "bdetts") == "度小美",
          "百度离线代号 f7 转成 度小美")
    check(NAME_LIB.lookup("duxiaomei", "0", "baidu") == "度小美",
          "百度在线代号 0 转成 度小美")
    check(NAME_LIB.lookup("stella", "stella", "DeepSeek") == "海星",
          "DeepSeek 的 stella 转成 海星")
    check(NAME_LIB.lookup("yuanbo", "yuanbo", "UC") == "说书袁伯",
          "UC 的 yuanbo 转成 说书袁伯")
    check(NAME_LIB.lookup("shuoshu_xiansheng", "shuoshu_xiansheng", "起点") == "说书先生",
          "起点的 说书先生 能查到")
    check(platform_from_engine("fanqie", "") == "番茄", "fanqie 识别为番茄平台")
    check(NAME_LIB.lookup("chengshudashu", "", "fanqie") == "成熟大叔",
          "番茄的 成熟大叔 能查到")
    check(NAME_LIB.lookup("shuige", "", "qqreader") == "水哥",
          "QQ阅读的 水哥 能查到")
    check(NAME_LIB.lookup("wuxianansheng", "", "feilu") == "武侠男声",
          "飞卢的 武侠男声 能查到")
    check(NAME_LIB.lookup("bingtang", "", "xiaomi") == "冰糖",
          "小米的 冰糖 能查到")
    check(NAME_LIB.lookup("XiaoXiao", "", "fanqie") == "晓晓",
          "新平台没收录的名字仍走全局唯一匹配")
    check(platform_from_engine("qwen3-tts-flash", "") == "千问", "qwen 识别为千问平台")
    check(NAME_LIB.lookup("Cherry", "", "qwen") == "芊悦", "千问的 芊悦 能查到")
    check(NAME_LIB.lookup("child_reqing", "", "sensecore") == "热情孩童",
          "商汤的 热情孩童 能查到")
    check(NAME_LIB.lookup("cn_male_chenyu", "", "unisound") == "晨宇",
          "云知声的 晨宇 能查到")
    check(NAME_LIB.lookup("feyinf", "", "aispeech") == "女老师风吟",
          "思必驰的 女老师风吟 能查到")
    check(NAME_LIB.lookup("beiming", "", "databaker") == "贝明",
          "标贝的 贝明 能查到")
    check(NAME_LIB.lookup("moyunxi", "", "moyin") == "魔云熙",
          "魔音工坊的 魔云熙 能查到")
    check(platform_from_engine("ttson", "") == "海豚配音", "ttson 识别为海豚配音平台")
    check(NAME_LIB.lookup("", "2", "ttson") == "宇祥-多情感",
          "海豚配音的数字 voice_id 2 能查到")
    check(NAME_LIB.lookup("yuxiangduoqinggan", "", "ttson") == "宇祥-多情感",
          "海豚配音的拼音名 宇祥-多情感 能查到")
    check(NAME_LIB.lookup("", "275", "ttson") == "宇栋",
          "海豚配音同名不同 ID 的 275 也能查到")
    entry = NAME_LIB.lookup_entry("", "lingbosong", "讯飞")
    check(entry and entry["name"] == "聆伯松" and entry["voice"] == "成年男声"
          and "反派老人" in entry["desc"],
          "聆伯松能查到，且带成年男声/描述")
    check(NAME_LIB.lookup("", "lingxiaolu", "讯飞") == "聆小璐",
          "聆小璐能查到")
    check(NAME_LIB.lookup("", "lingyouyou", "讯飞") == "聆佑佑",
          "聆佑佑能查到")
    check(platform_from_engine("doubao", "") == "豆包", "doubao 识别为豆包平台")
    check(NAME_LIB.lookup("", "multi_male_qingcang_v3_uranus_bigtts", "豆包") == "擎苍",
          "豆包 3.0 的擎苍能查到")
    check(NAME_LIB.lookup("", "wen-rou-tao-zi", "豆包") == "温柔桃子",
          "豆包 App 的温柔桃子能查到")
    app_entry = NAME_LIB.lookup_entry("", "yang-guang-tian-mei", "豆包")
    check(app_entry and app_entry["name"] == "阳光甜妹"
          and app_entry["voice"] == "青年女声" and "女·青年·温柔" in app_entry["desc"],
          "豆包 App 的阳光甜妹带音色/描述")
    check(clean_description("豆包App；女·青年·温柔") == "女·青年·温柔",
          "名称库描述里的“豆包App；”前缀会去掉")
    check(all("豆包App" not in (e.get("desc") or "") for e in NAME_LIB.entries),
          "名称库所有描述都不含“豆包App；”前缀")
    check(platform_for_item({"engine": "bdetts", "pack": "豆包AI(105).zip"}) == "豆包",
          "豆包 BDeTTS 离线包不误判成百度")
    check(platform_for_item({"engine": "bdetts", "pack": "百度离线包.zip"}) == "百度",
          "百度 BDeTTS 离线包仍识别为百度")
    check(name_without_meta("温柔桃子 女 | 青年 | 温柔") == "温柔桃子",
          "豆包名称后面的音色标签能清掉")
    check(apply_text_mode("温柔桃子", "前面加", "【豆包AI】") == "【豆包AI】温柔桃子",
          "批量改音色名：前面加前缀")
    check(apply_text_mode("温柔桃子", "后面加", "（豆包）") == "温柔桃子（豆包）",
          "批量改音色名：后面加后缀")
    check(apply_text_mode("温柔桃子", "替换为", "桃子") == "桃子"
          and apply_text_mode("温柔桃子", "不改", "X") == "温柔桃子",
          "批量改音色名：替换 / 不改")
    check(selection_export_name(
        r"E:\离线语音\【离线】 BDeTTS - 豆包AI(105)+剪映(2).zip",
        ["豆包AI"], 10) == "【离线】 豆包AI - 豆包AI(10).zip",
        "勾选导出按标签名和数量命名")
    check(selection_export_name(
        r"E:\离线语音\【离线】 BDeTTS - 豆包AI(105)+剪映(2).zip",
        ["豆包AI", "剪映"], 12) == "【离线】 豆包AI、剪映 - 勾选(12).zip",
        "勾选导出跨标签时列出多个标签名")
    check(export_engine_label_map([
        {"engine": "bdetts", "engine_label": "豆包AI"}]) == {"bdetts": "豆包AI"},
        "导出时标签名跟着选中音色走")
    check(export_engine_label_map([
        {"engine": "bdetts", "engine_label": "豆包AI"},
        {"engine": "bdetts", "engine_label": "剪映"}]) == {"bdetts": "豆包AI、剪映"},
        "同一代码跨标签导出时合并页签名")
    pack = os.path.join(tmp, "测试配置包.zip")
    with zipfile.ZipFile(pack, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("config.yaml", SELFTEST_CONFIG)
        z.writestr("engines.yaml", "engines:\n- code: sougou\n  name: 搜狗\n")
        z.writestr("sougou/avatar/aa.png", png_bytes(32, 32, (200, 60, 60)))
        z.writestr("sougou/acoustic/aa.bin", bytes(random.getrandbits(8) for _ in range(4096)))
        z.writestr("sougou/acoustic/bb.bin", bytes(random.getrandbits(8) for _ in range(4096)))
        z.writestr("sougou/acoustic/dd.bin", b"x" * 1024)
        z.writestr("msctts/5b7e/xiaofang.jet", b"y" * 2048)
        z.writestr("licence.dat", b"z" * 64)

    s = scan_pack(pack)
    check(s["mode"] == "config", "识别为 config.yaml 结构")
    keys = {(it["engine"], it["code"]) for it in s["items"]}
    check(("sougou", "aa") in keys and ("sougou", "bb") in keys, "解析出 sougou 的 aa/bb")
    check(("msctts", "cc") in keys, "解析出 msctts 的 cc")
    check(("sougou", "dd") in keys, "无配置的模型 dd 也出现在列表里")
    check(("msctts", "xiaofang") in keys, "msctts 的 .jet 模型被识别")
    aa = [it for it in s["items"] if it["engine"] == "sougou" and it["code"] == "aa"][0]
    check(aa["name"] == "阿甲" and aa["desc"] == "甲音", "名称/描述解析正确")
    check(aa["avatar_entry"] == "sougou/avatar/aa.png", "头像路径解析正确")
    check(aa["size"] == 4096 and aa["files"] == 1, "模型占用统计正确")
    check("licence" not in {it["code"] for it in s["items"]}, "licence.dat 不被当成音色")

    label_pack = os.path.join(tmp, "导出改标签.zip")
    keep_ab = [it["key"] for it in s["items"]
               if it["engine"] == "sougou" and it["code"] in ("aa", "bb")]
    build_pack(pack, label_pack, keep_keys=keep_ab,
               engine_labels={"sougou": "女小说旁白"})
    check(scan_pack(label_pack)["engine_labels"].get("sougou") == "女小说旁白",
          "导出时把 engines.yaml 的页签名一起改写")

    # 改名称（只改一行，其余字节不变）
    _, text0 = config_text_of(pack)
    backup_file(pack)
    entry, n, added = save_speaker(pack, "sougou", "aa", {"name": "新名字", "desc": "新描述"})
    _, text1 = config_text_of(pack)
    check(n == 2 and not added, "改名改描述写入 2 处")

    # 名称库批量写名：一次重写，拼音名变中文名
    nlpack = os.path.join(tmp, "名称库测试.zip")
    with zipfile.ZipFile(nlpack, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("config.yaml", """msctts:
- !!org.nobody.multitts.tts.speaker.Speaker
  code: x_xiaoyan
  desc: 测试
  gender: 0
  name: XiaoYan
  sampleRate: 16000
  speed: 1.0
  type: 0
  volume: 2.0
""")
    changed, added = apply_speaker_names(
        nlpack, [("msctts", "x_xiaoyan", "小燕", False, "青年女声")])
    _, nltext = config_text_of(nlpack)
    check(changed == 2 and added == 0 and "name: 小燕" in nltext
          and "desc: 青年女声" in nltext,
          "名称库批量写名：XiaoYan -> 小燕，同时写描述 青年女声")
    check("name: 新名字" in text1 and "desc: 新描述" in text1, "新名称/描述已写入 config")
    diff = [i for i, (a, b) in enumerate(zip(text0.splitlines(), text1.splitlines())) if a != b]
    check(len(diff) == 2, "除这两行外 config 其余行完全没动")
    check("avatar: aa.png" in text1 and "speed: 1.0" in text1, "其它字段原样保留")

    # 新增字段（原本没有 avatar 的 bb）
    save_speaker(pack, "sougou", "bb", {"avatar": "bb.png"})
    _, text2 = config_text_of(pack)
    check("avatar: bb.png" in text2, "缺失字段能补进 config")

    # 新增音色（带 locale/type/pitch/sampleRate）
    save_speaker(pack, "sougou", "ee",
                 {"name": "新音色", "type": "1", "locale": "zh-CN",
                  "pitch": "1.2", "sampleRate": "24000"}, allow_add=True)
    s_new = scan_pack(pack)
    ee = [x for x in s_new["items"] if x["engine"] == "sougou" and x["code"] == "ee"]
    check(bool(ee) and ee[0]["has_speaker"], "新建音色写进 config 并可被重新解析")
    check(bool(ee) and ee[0]["type"] == "1" and ee[0]["pitch"] == "1.2"
          and ee[0]["sampleRate"] == "24000", "新建条目的类型/音调/采样率正确")
    res = rename_speaker_code(pack, "sougou", "aa", "aa2")
    with zipfile.ZipFile(pack) as z:
        names = z.namelist()
    _, text3 = config_text_of(pack)
    check("code: aa2" in text3, "code 已改为 aa2")
    check("sougou/acoustic/aa2.bin" in names, "模型文件同步改名为 aa2.bin")
    check(not any(x.endswith("/acoustic/aa.bin") for x in names), "旧模型文件已不存在")
    check("sougou/avatar/aa2.png" in names, "头像文件名与 code 同名时一起改名")
    check("avatar: aa2.png" in config_text_of(pack)[1], "avatar 字段同步成新文件名")
    check(res["code"] == "aa2", "rename 返回新 code")

    # 头像替换
    new_png = png_bytes(64, 64, (20, 160, 90))
    before = sum(1 for i in zipfile.ZipFile(pack).infolist() if not i.is_dir())
    tgt = replace_avatar(pack, "sougou", "bb", new_png)
    with zipfile.ZipFile(pack) as z:
        data = z.read(tgt)
    check(tgt == "sougou/avatar/bb.png", "头像写到 <引擎>/avatar/<code>.png")
    check(data == new_png, "头像内容已写入")
    check(sum(1 for i in zipfile.ZipFile(pack).infolist() if not i.is_dir()) == before + 1,
          "新增头像不会打乱其它条目")

    # 删除音色 → 配置块与模型一起删
    out1 = os.path.join(tmp, "删一个.zip")
    r = build_pack(pack, out1, drop_keys=["sougou\u001fbb"])
    keys1 = {(it["engine"], it["code"]) for it in r["scan"]["items"]}
    with zipfile.ZipFile(out1) as z:
        names1 = z.namelist()
        text4 = z.read("config.yaml").decode("utf-8-sig")
    check(("sougou", "bb") not in keys1, "bb 已从配置移除")
    check(not any(n.endswith("/acoustic/bb.bin") for n in names1), "bb 的模型文件已删除")
    check("name: 阿丙" in text4, "其它引擎的配置完好")
    check("licence.dat" in names1, "公共文件保留")

    # 仅保留一个
    out2 = os.path.join(tmp, "只留一个.zip")
    r2 = build_pack(pack, out2, keep_keys=["msctts\u001fcc"])
    keys2 = {(it["engine"], it["code"]) for it in r2["scan"]["items"]}
    check(keys2 == {("msctts", "cc")}, "仅保留 cc 生效")

    # 六个都删掉应报错
    try:
        build_pack(pack, os.path.join(tmp, "空.zip"), keep_keys=[])
        check(False, "全删应报错")
    except ValueError:
        check(True, "全删被拦截")

    # 换引擎标签（App 顶部的 sougou / msctts 这些）
    pack2 = os.path.join(tmp, "换标签.zip")
    with zipfile.ZipFile(pack2, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("config.yaml", SELFTEST_CONFIG)
        z.writestr("sougou/avatar/aa.png", png_bytes(16, 16, (9, 9, 9)))
        z.writestr("sougou/acoustic/aa.bin", b"a" * 100)
        z.writestr("sougou/acoustic/bb.bin", b"b" * 100)
        z.writestr("msctts/5b7e/cc.jet", b"c" * 100)
    move_speaker_engine(pack2, "sougou", "bb", "msctts")
    s_mv = scan_pack(pack2)
    bb_items = [x for x in s_mv["items"] if x["code"] == "bb"]
    check(bool(bb_items) and bb_items[0]["engine"] == "msctts", "音色已移到 msctts 标签下")
    with zipfile.ZipFile(pack2) as z:
        n_mv = z.namelist()
        t_mv = z.read("config.yaml").decode("utf-8-sig")
    check("msctts/acoustic/bb.bin" in n_mv and "sougou/acoustic/bb.bin" not in n_mv,
          "模型文件跟着搬到新引擎目录")
    check(t_mv.index("code: bb") > t_mv.index("msctts:"), "config 里 bb 已挂到 msctts 段")
    check("name: 阿甲" in t_mv and "code: aa" in t_mv, "同包其它音色没被牵连")
    move_speaker_engine(pack2, "msctts", "bb", "brandnew")
    s_mv2 = scan_pack(pack2)
    check(any(x["engine"] == "brandnew" and x["code"] == "bb" for x in s_mv2["items"]),
          "目标引擎不存在时自动新建段")
    check("brandnew/acoustic/bb.bin" in zipfile.ZipFile(pack2).namelist(),
          "新建段的模型文件也搬到位")

    # 标签显示名（engines.yaml 的 name，就是 App 顶部页签文字）
    lbl = os.path.join(tmp, "标签.zip")
    with zipfile.ZipFile(lbl, "w") as z:
        z.writestr("config.yaml",
                   "bytedance:\n- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: BV001\n  name: 甜美少女\n  sampleRate: 24000\n")
        z.writestr("engines.yaml", "!!org.nobody.multitts.tts.engine.EngineConfig\n"
                                   "engines:\n- code: bytedance\n  name: 字节跳动\n"
                                   "  note: ''\n  type: inner\n")
        z.writestr("bytedance/acoustic/BV001.bin", b"x" * 10)
    s_l = scan_pack(lbl)
    check(s_l["engine_labels"].get("bytedance") == "字节跳动", "读到引擎的标签显示名")
    check(s_l["items"][0]["engine_label"] == "字节跳动", "音色带上了标签显示名")
    update_engine_label(lbl, "bytedance", "字节跳动AI")
    s_l2 = scan_pack(lbl)
    check(s_l2["engine_labels"].get("bytedance") == "字节跳动AI", "改标签名写回了 engines.yaml")
    t_l = zipfile.ZipFile(lbl).read("engines.yaml").decode("utf-8-sig")
    check("name: 字节跳动AI" in t_l and "note: ''" in t_l and "type: inner" in t_l,
          "改标签只动 name，其它引擎字段保留")
    update_engine_label(lbl, "neweng", "新引擎")
    check(scan_pack(lbl)["engine_labels"].get("neweng") == "新引擎", "给新引擎补标签条目")

    # 体检 / 修复：病包应该能查出来并修好
    bad = os.path.join(tmp, "病包.zip")
    bad_cfg = ("bdetts:\n"
               "- !!org.nobody.multitts.tts.speaker.Speaker\n"
               "  avatar: nope.png\n"
               "  code: aa\n"
               "  gender: 男\n"
               "  name: 坏音\n"
               "  type: 离线\n"
               "- !!org.nobody.multitts.tts.speaker.Speaker\n"
               "  avatar: ok.png\n"
               "  code: bb\n"
               "  gender: 0\n"
               "  name: 好音\n"
               "  type: 0\n")
    with zipfile.ZipFile(bad, "w") as z:
        z.writestr("包内/config.yaml", bad_cfg.encode("gbk"))
        z.writestr("包内/bdetts/acoustic/aa.voc.dat", b"a" * 50)
        z.writestr("包内/bdetts/acoustic/bb.voc.dat", b"b" * 50)
        z.writestr("包内/bdetts/avatar/ok.png", png_bytes(16, 16, (4, 4, 4)))
        z.writestr("包内/__MACOSX/._x", b"junk")
        z.writestr("包内/Thumbs.db", b"junk")
    d = diagnose_pack(bad)
    codes = {i["code"] for i in d["items"]}
    check("nested_dir" in codes, "体检：发现多套了一层目录")
    check("config_encoding" in codes, "体检：发现 config.yaml 是 GBK")
    check("bad_gender" in codes and "bad_type" in codes, "体检：发现非法性别/类型")
    check("avatar_missing" in codes, "体检：发现头像指向不存在的文件")
    check("junk_files" in codes, "体检：发现系统垃圾文件")
    rp = repair_pack(bad)
    d2 = diagnose_pack(rp["dst"])
    check(not [i for i in d2["items"] if i["level"] == "error"], "修复后没有致命问题")
    s_fix = scan_pack(rp["dst"])
    check(s_fix["mode"] == "config" and s_fix["items"]
          and s_fix["items"][0]["code"] == "aa", "修复后的包能正常识别音色")
    with zipfile.ZipFile(rp["dst"]) as z:
        nn = z.namelist()
        t_fix = z.read("config.yaml").decode("utf-8")
    check("config.yaml" in nn and "bdetts/acoustic/aa.voc.dat" in nn, "修复后是根目录结构")
    check(not any(n.startswith("包内/") or "__MACOSX" in n for n in nn), "外层目录和垃圾文件已清理")
    check("gender: 0" in t_fix and "type: 0" in t_fix, "非法性别/类型改成合法值")
    check("nope.png" not in t_fix, "失效的头像字段已清掉")
    check("avatar: ok.png" in t_fix, "本来存在的头像字段没被误删")

    class _FakeInfo(object):
        flag_bits = 0

    fi = _FakeInfo()
    fi.filename = "中文.txt".encode("gbk").decode("cp437")
    nm_fix, ok_fix = _zip_info_name(fi)
    check(nm_fix == "中文.txt" and not ok_fix, "体检：能认出没标 UTF-8 的中文文件名")

    bad2 = os.path.join(tmp, "缺引擎.zip")
    with zipfile.ZipFile(bad2, "w") as z:
        z.writestr("config.yaml", "myeng:\n- !!org.nobody.multitts.tts.speaker.Speaker\n"
                                  "  code: mm\n  name: 某音\n")
        z.writestr("engines.yaml", "!!org.nobody.multitts.tts.engine.EngineConfig\n"
                                   "engines:\n- code: sougou\n  name: 搜狗离线\n")
        z.writestr("myeng/acoustic/mm.bin", b"m" * 20)
    d3 = diagnose_pack(bad2)
    check(any(i["code"] == "engine_not_registered" for i in d3["items"]),
          "体检：发现引擎没在 engines.yaml 注册")
    rp2 = repair_pack(bad2)
    d4 = diagnose_pack(rp2["dst"])
    check(not any(i["code"] == "engine_not_registered" for i in d4["items"]),
          "修复：缺的引擎已补登记")
    check(scan_pack(rp2["dst"])["items"][0]["code"] == "mm", "补登记后音色仍能识别")

    # 老式 voices 目录包仍可用
    folder = os.path.join(tmp, "目录包.zip")
    with zipfile.ZipFile(folder, "w") as z:
        z.writestr("config.yaml", "bdetts:\n")
        z.writestr("voices/bv001/icon.png", png_bytes(16, 16, (1, 2, 3)))
        z.writestr("voices/bv001/a.jet", b"a" * 100)
        z.writestr("voices/bv002/b.jet", b"b" * 100)
    fs = scan_pack(folder)
    check(fs["mode"] == "folder" and len(fs["items"]) == 2, "老式目录包回退识别正常")

    # 标准布局：<引擎>/<厂商>/<代号>_streaming/（字节跳动）与 <引擎>/<代号>/（微软）
    std = os.path.join(tmp, "标准布局.zip")
    with zipfile.ZipFile(std, "w") as z:
        z.writestr("config.yaml",
                   "bytedance:\n- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: BV001\n  name: 甜\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: BV004\n  name: 朗\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: BV004-md\n  name: 朗md\n")
        z.writestr("bytedance/fanqie/BV001_streaming/ptl.dat", b"a" * 1000)
        z.writestr("bytedance/midu/BV001_streaming/ptl.idx", b"i" * 100)
        z.writestr("bytedance/fanqie/BV004_streaming/ptl.dat", b"b" * 500)
        z.writestr("bytedance/fanqie/zh-cn/frontend/g2p/mnc/unified_rule.txt", b"r" * 50)
        z.writestr("bytedance/midu/speech_license.licbag", b"l" * 30)
        z.writestr("bytedance/icon.png", png_bytes(16, 16, (9, 9, 9)))
        z.writestr("bytedance/cover.jpg", b"cover")
    st = scan_pack(std)
    check([x["code"] for x in st["items"]] == ["BV001", "BV004", "BV004-md"],
          "标准布局：只列 config 里的音色，不出 ptl / 授权假音色")
    check(all(x["has_speaker"] for x in st["items"]),
          "标准布局：引擎图标/封面不被当成假音色")
    b1 = [x for x in st["items"] if x["code"] == "BV001"][0]
    check(b1["files"] == 2 and b1["size"] == 1100, "标准布局：模型按 <代号>_streaming 目录归属")
    md = [x for x in st["items"] if x["code"] == "BV004-md"][0]
    check(md.get("shared_from") == "BV004", "同族变体标成共用母代号模型")
    dstd = diagnose_pack(std)
    check(not any(i["code"] == "voice_no_model" for i in dstd["items"]),
          "标准布局不再误报缺模型")

    # MultiTTS 兼容：fanqie 模型搬到 midu、补齐目录条目、清掉未保留音色
    std2 = os.path.join(tmp, "标准布局_兼容.zip")
    rb = build_pack(std, std2, keep_keys=["bytedance\u001fBV001", "bytedance\u001fBV004"])
    with zipfile.ZipFile(std2) as z:
        nn2 = z.namelist()
        t2 = z.read("config.yaml").decode("utf-8")
    check("bytedance/midu/BV001_streaming/" in nn2
          and "bytedance/midu/BV001_streaming/ptl.dat" in nn2,
          "兼容：只有 fanqie 的模型会自动搬到 midu")
    check(all("fanqie" not in n for n in nn2), "兼容：不再保留 MultiTTS 读不到的 fanqie 目录")
    check("param: midu" in t2, "兼容：param 统一写成 midu")
    check(rb["scan"]["items"] and all(x["files"] > 0 for x in rb["scan"]["items"]),
          "兼容：保留的音色都还有模型文件")

    # 在线语音包：只有 config + engines，没有模型/头像，也要能识别与导出
    online = os.path.join(tmp, "在线包.zip")
    online_cfg = (
        "mstrans:\n"
        "- !!org.nobody.multitts.tts.speaker.Speaker\n"
        "  avatar: null\n"
        "  code: zh-CN-XiaoxiaoNeural\n"
        "  desc: zh-CN, Xiaoxiao\n"
        "  extendUI: '[{''code'': ''style'', ''name'': ''风格''}]'\n"
        "  gender: 0\n"
        "  name: 晓晓\n"
        "  param: zh-CN-XiaoxiaoNeural,Default,@style,@styleDegree\n"
        "  sampleRate: 24000\n"
        "  type: 1\n"
        "- !!org.nobody.multitts.tts.speaker.Speaker\n"
        "  avatar: null\n"
        "  code: en-US-AriaNeural\n"
        "  desc: en-US, Aria\n"
        "  extendUI: null\n"
        "  gender: 0\n"
        "  name: Aria\n"
        "  param: en-US-AriaNeural,Default,Default,1.0\n"
        "  sampleRate: 24000\n"
        "  type: 1\n")
    online_eng = ("!!org.nobody.multitts.tts.engine.EngineConfig\nengines:\n"
                  "- code: mstrans\n  name: 微软翻译\n  type: inner\n"
                  "  param: |-\n    {\n      \"audioFormat\": \"audio-24khz-48kbitrate-mono-mp3\"\n    }\n")
    with zipfile.ZipFile(online, "w") as z:
        z.writestr("config.yaml", online_cfg)
        z.writestr("engines.yaml", online_eng)
    so = scan_pack(online)
    check(len(so["items"]) == 2 and so["items"][0]["locale"] == "zh-CN"
          and so["items"][0]["type"] == "1", "在线包：识别音色、类型，并从 code 补出语言")
    check(diagnose_pack(online)["errors"] == 0, "在线包：0 模型不误报错")
    online_out = os.path.join(tmp, "在线包_只留一个.zip")
    build_pack(online, online_out, keep_keys=["mstrans\u001fzh-CN-XiaoxiaoNeural"])
    with zipfile.ZipFile(online_out) as z:
        onames = z.namelist()
        ocfg = z.read("config.yaml").decode("utf-8")
        oeng = z.read("engines.yaml").decode("utf-8")
    check(onames == ["config.yaml", "engines.yaml"] and ocfg.count("Speaker") == 1
          and "param: zh-CN-XiaoxiaoNeural,Default,@style,@styleDegree" in ocfg,
          "在线包：导出保留 param / extendUI，只留选中音色")
    check(oeng == online_eng, "在线包：engines.yaml 原样保留")
    online_ren = os.path.join(tmp, "在线包_改名.zip")
    shutil.copy(online, online_ren)
    rr = rename_speaker_code(online_ren, "mstrans", "zh-CN-XiaoxiaoNeural", "zh-CN-Xiaoxiao2Neural")
    rsc = scan_pack(online_ren)
    ritem = [x for x in rsc["items"] if x["code"] == "zh-CN-Xiaoxiao2Neural"]
    check(rr["renamed_files"] == [] and ritem
          and ritem[0]["param"].startswith("zh-CN-Xiaoxiao2Neural,"),
          "在线包：改代号同步 param 第一段，且不误改名文件")

    # 讯飞配音：param 是数字 ID 或 @style，不是代号，改代号不能动 param
    style_pack = os.path.join(tmp, "在线包_讯飞参数.zip")
    style_cfg = (
        "xfpeiyin:\n"
        "- !!org.nobody.multitts.tts.speaker.Speaker\n"
        "  avatar: null\n"
        "  code: xinya\n"
        "  name: 欣雅\n"
        "  param: '@style'\n"
        "  type: 1\n"
        "- !!org.nobody.multitts.tts.speaker.Speaker\n"
        "  avatar: null\n"
        "  code: haiyanglaoshi\n"
        "  name: 海洋老师\n"
        "  param: '559766770'\n"
        "  type: 1\n")
    style_eng = ("!!org.nobody.multitts.tts.engine.EngineConfig\nengines:\n"
                 "- code: xfpeiyin\n  name: 讯飞配音\n")
    with zipfile.ZipFile(style_pack, "w") as z:
        z.writestr("config.yaml", style_cfg)
        z.writestr("engines.yaml", style_eng)
    rename_speaker_code(style_pack, "xfpeiyin", "xinya", "xinya2")
    rename_speaker_code(style_pack, "xfpeiyin", "haiyanglaoshi", "haiyanglaoshi2")
    ssc = scan_pack(style_pack)
    sitems = {x["code"]: x for x in ssc["items"]}
    check(sitems.get("xinya2") and sitems["xinya2"]["param"] == "@style",
          "在线包：讯飞 @style 参数不被改代号覆盖")
    check(sitems.get("haiyanglaoshi2")
          and sitems["haiyanglaoshi2"]["param"] == "559766770",
          "在线包：讯飞数字发音人 ID 不被改代号覆盖")

    check(extract_pack_stem({"engine": "http_yx520", "engine_label": "yx520",
                             "code": "1", "name": "TVB女"}) == "yx520_TVB女_1",
          "提取命名：引擎_名称_代号")
    check(extract_pack_stem({"engine": "xfpeiyin", "engine_label": "讯飞配音",
                             "code": "haiyanglaoshi", "name": "海洋老师"})
          == "讯飞配音_海洋老师_haiyanglaoshi", "提取命名：中文名与代号都保留")
    bad_stem = extract_pack_stem({"engine": "e", "engine_label": "引擎",
                                  "code": "c", "name": 'a/b:c*?'})
    check(all(ch not in bad_stem for ch in '\\/:*?"<>|')
          and bad_stem.startswith("引擎_") and bad_stem.endswith("_c"),
          "提取命名：非法字符替换成下划线")
    online_new = os.path.join(tmp, "在线包_新增.zip")
    shutil.copy(online, online_new)
    save_speaker(online_new, "mstrans", "zh-CN-YunxiNeural",
                 {"name": "云希", "type": "1", "locale": "zh-CN",
                  "param": "zh-CN-YunxiNeural,Default,Default,1.0"}, allow_add=True)
    nsc = scan_pack(online_new)
    nitem = [x for x in nsc["items"] if x["code"] == "zh-CN-YunxiNeural"]
    check(nitem and nitem[0]["param"] == "zh-CN-YunxiNeural,Default,Default,1.0",
          "在线包：新建音色能写入 param")

    # 只有模型、config 是占位（搜狗基础包那种），应能自动补配置
    empty = os.path.join(tmp, "空配置搜狗.zip")
    with zipfile.ZipFile(empty, "w") as z:
        z.writestr("config.yaml", "bdetts:")
        z.writestr("sougou/acoustic/amupro.bin", b"m" * 300)
        z.writestr("sougou/acoustic/taotao.bin", b"t" * 100)
        z.writestr("sougou/avatar/hunhouman.png", png_bytes(16, 16, (4, 5, 6)))
        z.writestr("sougou/dict_zh.dat", b"d" * 50)
        z.writestr("sougou/engdict.dat", b"e" * 50)
    de = diagnose_pack(empty)
    check(any(i["code"] == "no_voices_autofill" and i["fixable"] for i in de["items"]),
          "空配置包：体检指出可按模型补配置")
    re_ = repair_pack(empty)
    se = scan_pack(re_["dst"])
    check([x["code"] for x in se["items"]] == ["amupro", "taotao"],
          "空配置包：补出 2 条音色，词典文件不算音色")
    am = [x for x in se["items"] if x["code"] == "amupro"][0]
    check(am["name"] == "阿牧" and am["gender"] == "1" and am["avatar"] == "hunhouman.png",
          "空配置包：搜狗音色用官方名称/性别/头像")
    check(se["engine_labels"].get("sougou") == "搜狗离线", "空配置包：新建 engines.yaml 并登记引擎")
    check(diagnose_pack(re_["dst"])["errors"] == 0, "空配置包：修完无致命问题")

    # 按音色名补描述：只填空的，人名不硬编，已有描述不动
    desc_pack = os.path.join(tmp, "补描述.zip")
    with zipfile.ZipFile(desc_pack, "w") as z:
        z.writestr("config.yaml",
                   "sougou:\n- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: aa\n  name: 甜美少女\n  desc: null\n  gender: 0\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: bb\n  name: 祁柔\n  desc: null\n  gender: 0\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: cc\n  name: 温柔淑女\n  desc: 已有描述\n  gender: 0\n")
    ds = scan_pack(desc_pack)
    props = suggest_descriptions(ds)
    check([p["code"] for p in props] == ["aa"], "补描述：只挑空描述且名字有特征词的音色")
    done = autofill_descriptions(desc_pack)
    ds2 = scan_pack(desc_pack)
    by_code = {x["code"]: x["desc"] for x in ds2["items"]}
    check(by_code.get("aa") == "甜美少女" and by_code.get("cc") == "已有描述",
          "补描述：写上推断值，已有描述不覆盖")
    check(by_code.get("bb") == "", "补描述：人名字音色不乱编")

    # 试听样本：基频 / 语速 / 描述 / 按代号匹配
    import wave as _wave
    import struct as _struct
    smp_dir = os.path.join(tmp, "samples")
    os.makedirs(smp_dir, exist_ok=True)

    def _synth(f0, rate, name, sec=2.5):
        p = os.path.join(smp_dir, name)
        n = int(16000 * sec)
        buf = bytearray()
        for i in range(n):
            t = i / 16000.0
            am = (0.5 + 0.5 * math.sin(2 * math.pi * rate * t)) ** 2
            v = (math.sin(2 * math.pi * f0 * t)
                 + 0.4 * math.sin(4 * math.pi * f0 * t)) * am * 0.5
            buf += _struct.pack("<h", int(max(-1.0, min(1.0, v)) * 32767))
        with _wave.open(p, "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(16000)
            w.writeframes(bytes(buf))
        return p

    low = _synth(120, 3.0, "bb.wav")
    high = _synth(250, 5.0, "f250.wav")
    m_low = analyze_voice_sample(low)
    m_high = analyze_voice_sample(high)
    check(abs(m_low["f0"] - 120) <= 4, "试听样本：120Hz 基频测得出")
    check(abs(m_low["rate"] - 3.0) <= 0.6, "试听样本：3 音节/秒的语速测得出")
    check(describe_metrics(m_low, "1") == "磁性男声", "试听样本：低男声按测量值取词")
    check(describe_metrics(m_high, "0") in ("少女音", "软萌萝莉"),
          "试听样本：高女声按测量值取词")
    bd_like = scan_pack(desc_pack)
    sample_rows = suggest_sample_descriptions(bd_like, smp_dir)
    check(any(r[0]["code"] == "bb" for r in sample_rows), "试听样本：按名称匹配到音色")

    # 头像素材库：按性别 + 年龄感配图、批量改标签
    pool_dir = os.path.join(tmp, "pool")
    os.makedirs(pool_dir, exist_ok=True)
    png_head = b"\x89PNG\r\n\x1a\n"
    png_old = png_head + b"O" * 2200
    png_boy = png_head + b"B" * 2200
    png_kid = png_head + b"K" * 2200
    png_lady = png_head + b"L" * 2200
    pool_zip = os.path.join(pool_dir, "素材包.zip")
    with zipfile.ZipFile(pool_zip, "w") as z:
        z.writestr("pool/config.yaml",
                   "pool:\n- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: m1\n  name: 沧桑大叔\n  gender: 1\n  avatar: male_old.png\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: m2\n  name: 文艺少年\n  gender: 1\n  avatar: male_boy.png\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: f1\n  name: 软萌萝莉\n  gender: 0\n  avatar: female_kid.png\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: f2\n  name: 温柔御姐\n  gender: 0\n  avatar: female_lady.png\n")
        z.writestr("pool/avatar/male_old.png", png_old)
        z.writestr("pool/avatar/male_boy.png", png_boy)
        z.writestr("pool/avatar/female_kid.png", png_kid)
        z.writestr("pool/avatar/female_lady.png", png_lady)
    av_pack = os.path.join(tmp, "需要头像.zip")
    with zipfile.ZipFile(av_pack, "w") as z:
        z.writestr("config.yaml",
                   "sougou:\n- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: mv\n  name: 成熟大叔\n  gender: 1\n  desc: null\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: mb\n  name: 文艺少年\n  gender: 1\n  desc: null\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  code: fk\n  name: 软萌萝莉\n  gender: 0\n  desc: null\n")
        z.writestr("engines.yaml",
                   "!!org.nobody.multitts.tts.engine.EngineConfig\nengines:\n"
                   "- code: sougou\n  name: 旧名\n")
    check(infer_age_rank("成熟大叔") == 3 and infer_age_rank("文艺少年") == 1
          and infer_age_rank("软萌萝莉") == 0, "年龄感：名字能分出大叔/少年/萝莉")
    pool_items = build_avatar_pool(pool_dir)["items"]
    check(len(pool_items) == 4, "头像素材库：扫出 4 张带性别与年龄感的头像")
    got = autofill_avatars(av_pack, pool_items)
    check(len(got) == 3, "头像素材库：三个空头像音色都补上")
    with zipfile.ZipFile(av_pack) as z:
        av_names = [n for n in z.namelist() if "/avatar/" in n and not n.endswith("/")]
        cfg = z.read("config.yaml").decode("utf-8")
        mv_bytes = z.read("sougou/avatar/mv.png")
        mb_bytes = z.read("sougou/avatar/mb.png")
        fk_bytes = z.read("sougou/avatar/fk.png")
    check(len(av_names) == 3 and "avatar: mv.png" in cfg and "avatar: fk.png" in cfg,
          "头像素材库：图片与 avatar 字段都写进包")
    check("sougou/avatar/" in zipfile.ZipFile(av_pack).namelist(),
          "头像素材库：写了 avatar/ 目录条目（MultiTTS 导入必需）")
    check(mv_bytes == png_old and mb_bytes == png_boy and fk_bytes == png_kid,
          "头像素材库：大叔配老成图、少年配少年图、萝莉配童图")
    r = update_engine_labels(av_pack, {"sougou": "搜狗离线", "bdetts": "百度离线"})
    meta = read_engines_yaml(av_pack)
    check("搜狗离线" in (meta["text"] or "") and "百度离线" in (meta["text"] or ""),
          "批量改标签：一次写两个引擎名")
    check(r["added"] == 1, "批量改标签：缺的引擎会补登记")

    # 批量改字段 / 重复代号 / 缺模型 / 备份 / 清单
    r = batch_update_speakers(av_pack, [("sougou", "mv", {"gender": "0", "speed": "1.2",
                                                           "name": "大叔甲"}),
                                        ("sougou", "mb", {"speed": "0.9"})])
    sc = scan_pack(av_pack)
    by_code2 = {x["code"]: x for x in sc["items"]}
    check(r["fields"] >= 4 and by_code2["mv"]["gender"] == "0"
          and by_code2["mv"]["speed"] == "1.2" and by_code2["mb"]["speed"] == "0.9"
          and by_code2["mv"]["name"] == "大叔甲",
          "批量改字段：一次写入多个音色的多个字段（含音色名）")
    arcs = batch_replace_avatars(av_pack, [
        {"engine": "sougou", "code": "mv", "data": png_lady, "name": "mv.png"},
        {"engine": "sougou", "code": "mb", "data": png_lady, "name": "mb.png"}])
    with zipfile.ZipFile(av_pack) as z:
        cfg_av = z.read("config.yaml").decode("utf-8")
        mv2 = z.read("sougou/avatar/mv.png")
    check(len(arcs) == 2 and mv2 == png_lady and "avatar: mv.png" in cfg_av,
          "批量写头像：一次重打包写多张并同步 avatar 字段")

    dup_pack = os.path.join(tmp, "重复代号.zip")
    with zipfile.ZipFile(dup_pack, "w") as z:
        z.writestr("config.yaml",
                   "sougou:\n- !!org.nobody.multitts.tts.speaker.Speaker\n  code: aa\n  name: 甲\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n  code: aa\n  name: 乙\n"
                   "- !!org.nobody.multitts.tts.speaker.Speaker\n  code: bb\n  name: 丙\n")
        z.writestr("sougou/acoustic/bb.voc.dat", b"x" * 64)
    dscan = scan_pack(dup_pack)
    check(len(find_duplicate_codes(dscan)) == 1, "重复代号：能检出同引擎下的重复 code")
    fixed = fix_duplicate_codes(dup_pack)
    dscan2 = scan_pack(dup_pack)
    codes = [x["code"] for x in dscan2["items"] if x["has_speaker"]]
    check(len(fixed) == 1 and len(codes) == len({c.lower() for c in codes}) and "aa_2" in codes,
          "重复代号：一键改成 aa_2，不再重复")
    check(len(missing_model_items(dscan2)) >= 2, "缺模型：认出没有模型文件的音色")
    open(dup_pack + ".bak.20260101", "wb").write(b"bak")
    check(len(list_backups(dup_pack)) >= 1, "备份管理：能列出 .bak 时间戳备份")
    csv_path = os.path.join(tmp, "清单.csv")
    n_csv = export_inventory_csv(scan_pack(av_pack), csv_path)
    with open(csv_path, "r", encoding="utf-8-sig") as fh:
        rows_csv = fh.read().strip().splitlines()
    check(n_csv == len(scan_pack(av_pack)["items"]) and len(rows_csv) == n_csv + 1,
          "导出清单：CSV 行数与音色数一致")

    ign = {"items": ["%s|pool/avatar/male_old.png" % pool_zip], "packs": []}
    save_avatar_ignore(pool_dir, ign)
    clear_avatar_pool_cache()
    pool_after = build_avatar_pool(pool_dir)["items"]
    check(len(pool_after) == 3 and all(c["base"] != "male_old.png" for c in pool_after),
          "素材库黑名单：拉黑的图不再进候选")
    save_avatar_ignore(pool_dir, {"items": [], "packs": []})
    clear_avatar_pool_cache()

    # 备份 / 恢复
    check(os.path.exists(pack + ".bak"), "改动前生成了 .bak")
    restore_backup(pack)
    check(zipfile.ZipFile(pack).testzip() is None, "恢复备份后包完好")

    # 本地配置持久化
    cfgp = os.path.join(tmp, "cfg", "settings.json")
    save_settings({"output_dir": r"D:\导出", "avatar_root": r"E:\头像",
                   "auto_avatar": False, "merge_dir": r"E:\微软包"}, cfgp)
    got, err = load_settings(cfgp)
    check(not err and got["output_dir"] == r"D:\导出"
          and got["avatar_root"] == r"E:\头像" and got["auto_avatar"] is False
          and got["merge_dir"] == r"E:\微软包"
          and not os.path.exists(cfgp + ".tmp"),
          "本地配置：保存后可原样读回，没留下临时文件")
    miss, err2 = load_settings(os.path.join(tmp, "cfg", "none.json"))
    check(err2 == "" and miss["output_dir"] == ""
          and miss["avatar_root"] == DEFAULT_AVATAR_ROOT
          and miss["auto_avatar"] is True and miss["merge_dir"] == "",
          "本地配置：文件不存在时用默认值")
    check(merge_start_dir({"merge_dir": tmp, "outdir": r"D:\导出"}) == tmp
          and merge_start_dir({"merge_dir": "", "outdir": tmp}) == tmp
          and merge_start_dir({"merge_dir": "", "outdir": "", "path":
                               os.path.join(tmp, "包.zip")}) == tmp,
          "合并窗口：优先记住上次目录，其次输出目录/当前包目录")
    badp = os.path.join(tmp, "cfg", "bad.json")
    with open(badp, "w", encoding="utf-8") as fh:
        fh.write("{bad")
    bad, err3 = load_settings(badp)
    check(bool(err3) and bad["auto_avatar"] is True, "本地配置：损坏文件不崩溃，回落默认值")
    bomp = os.path.join(tmp, "cfg", "bom.json")
    with open(bomp, "w", encoding="utf-8-sig") as fh:
        json.dump({"output_dir": r"E:\BOM", "auto_avatar": False}, fh)
    bom, errb = load_settings(bomp)
    check(not errb and bom["output_dir"] == r"E:\BOM" and bom["auto_avatar"] is False,
          "本地配置：记事本带 BOM 的 UTF-8 也能读")
    longp = r"C:\Users\Administrator\Doubao\chats\2026-12-19\new-chat-10\v33_test\导出"
    check(shorten_path(longp) == "C:" + os.sep + "…" + os.sep + "v33_test" + os.sep + "导出"
          and len(shorten_path("x" * 100)) <= 42,
          "界面：长输出目录缩成盘符+末两级，不挤掉按钮")
    check("1.0" in SPEED_PRESETS and "1.0" in PITCH_PRESETS
          and len(SPEED_PRESETS) >= 5 and len(PITCH_PRESETS) >= 5,
          "界面：语速/音调选择框带常用值，默认 1.0 在列表里")
    old_env = os.environ.get("MULTITTS_SETTINGS")
    try:
        os.environ["MULTITTS_SETTINGS"] = cfgp
        check(settings_path() == os.path.abspath(cfgp), "本地配置：环境变量可指定路径")
    finally:
        if old_env is None:
            os.environ.pop("MULTITTS_SETTINGS", None)
        else:
            os.environ["MULTITTS_SETTINGS"] = old_env

    # 多包合并：同引擎同代号自动改名、头像跟着改、engines 按代码合并
    mpa = os.path.join(tmp, "合并A.zip")
    mpb = os.path.join(tmp, "合并B.zip")
    mpc = os.path.join(tmp, "合并C.zip")
    cfg_a = ("sougou:\n"
             "- !!org.nobody.multitts.tts.speaker.Speaker\n"
             "  avatar: aa.png\n  code: aa\n  name: 阿甲\n")
    cfg_b = ("sougou:\n"
             "- !!org.nobody.multitts.tts.speaker.Speaker\n"
             "  avatar: aa.png\n  code: aa\n  name: 阿甲B\n")
    cfg_c = ("msctts:\n"
             "- !!org.nobody.multitts.tts.speaker.Speaker\n"
             "  avatar: null\n  code: cc\n  name: 小芳\n")
    for path, cfg, eng, eng_name in (
            (mpa, cfg_a, "sougou", "搜狗"),
            (mpb, cfg_b, "sougou", "搜狗B"),
            (mpc, cfg_c, "msctts", "微软")):
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("config.yaml", cfg)
            z.writestr("engines.yaml",
                       "engines:\n- code: %s\n  name: %s\n" % (eng, eng_name))
            if eng == "sougou":
                z.writestr("sougou/avatar/aa.png", png_bytes(16, 16, (1, 2, 3)))
                z.writestr("sougou/acoustic/aa.bin", b"a" * 100)
            else:
                z.writestr("msctts/cc/cc.jet", b"c" * 100)

    mp = build_merge_plan([mpa, mpb, mpc])
    check(not mp["errors"] and len(mp["items"]) == 3, "合并预览读到 3 个音色")
    check(len(mp["code_renames"]) == 1
          and mp["code_renames"][0]["old"] == "aa"
          and mp["code_renames"][0]["new"] == "aa_2", "同引擎同代号自动改成 aa_2")
    check(bool(mp["label_conflicts"])
          and mp["label_conflicts"][0]["engine"] == "sougou", "同引擎不同标签给出冲突报告")
    mp_out = os.path.join(tmp, "合并结果.zip")
    mr = merge_packs(mp, mp_out)
    check(mr["items"] == 3 and len(mr["engines"]) == 2, "合并包写入 3 个音色 / 2 个引擎")
    with zipfile.ZipFile(mp_out) as z:
        mn = z.namelist()
        mt = z.read("config.yaml").decode("utf-8-sig")
        me = z.read("engines.yaml").decode("utf-8-sig")
    check("sougou/acoustic/aa_2.bin" in mn and "sougou/avatar/aa_2.png" in mn,
          "合并时模型和头像跟着新代号改名")
    check("code: aa_2" in mt and "code: cc" in mt, "config 里两个引擎的条目都在")
    check(me.count("code: sougou") == 1 and "name: 搜狗" in me,
          "engines.yaml 按引擎代码去重，保留第一个标签")

    # 同引擎代码但 URL/密钥不同：必须拦下，不能把两份在线配置硬并成一份
    mp_key = os.path.join(tmp, "合并密钥不同.zip")
    with zipfile.ZipFile(mpa) as zin, zipfile.ZipFile(mp_key, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info)
            if info.filename == "engines.yaml":
                data = ("engines:\n- code: sougou\n  name: 搜狗\n"
                        "  url: http://example.com/key2\n").encode("utf-8")
            zout.writestr(info, data)
    mk = build_merge_plan([mpa, mp_key])
    check(any("配置和前面的包不同" in e for e in mk["errors"]),
          "同引擎代码但 URL/密钥不同时拒绝硬合并")

    # 数字/短横线开头的引擎代码：config 段名必须加引号，否则 YAML 会当数字键
    mp_num = os.path.join(tmp, "合并数字引擎.zip")
    with zipfile.ZipFile(mp_num, "w") as z:
        z.writestr("config.yaml",
                   "123:\n- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  avatar: null\n  code: n1\n  name: 数字引擎音色\n")
        z.writestr("engines.yaml",
                   "engines:\n- code: '123'\n  name: 数字引擎\n")
    mn_plan = build_merge_plan([mp_num])
    mn_out = os.path.join(tmp, "合并数字引擎_结果.zip")
    merge_packs(mn_plan, mn_out)
    with zipfile.ZipFile(mn_out) as z:
        mn_cfg = z.read("config.yaml").decode("utf-8")
    mn_scan = scan_pack(mn_out)
    check("'123':" in mn_cfg and mn_scan["items"][0]["engine"] == "123",
          "数字引擎代码的 config 段名加引号，仍能扫描")

    # 在线包同代号合并：param 第一段也要跟着改，不能只改 code
    mp_param = os.path.join(tmp, "合并在线参数.zip")
    with zipfile.ZipFile(mp_param, "w") as z:
        z.writestr("config.yaml",
                   "mstrans:\n- !!org.nobody.multitts.tts.speaker.Speaker\n"
                   "  avatar: null\n  code: cc\n  name: 晓晓\n"
                   "  param: cc,Default,@style,1.0\n  type: 1\n")
        z.writestr("engines.yaml", "engines:\n- code: mstrans\n  name: 微软翻译\n")
    mp_param_plan = build_merge_plan([mp_param, mp_param])
    mp_param_out = os.path.join(tmp, "合并在线参数_结果.zip")
    merge_packs(mp_param_plan, mp_param_out)
    with zipfile.ZipFile(mp_param_out) as z:
        mp_param_cfg = z.read("config.yaml").decode("utf-8")
    check("code: cc_2" in mp_param_cfg and "cc_2,Default,@style,1.0" in mp_param_cfg,
          "同引擎在线代号改名时 param 第一段同步")

    shutil.rmtree(tmp, ignore_errors=True)
    print("\n结果：%s" % ("全部通过" if ok else "存在失败项"))
    return 0 if ok else 1


# --------------------------------------------------------------------------
# 界面
# --------------------------------------------------------------------------

def disable_windows_file_drop(widget):
    """把挂在 Tk 窗口上的原生窗口过程恢复回去，并停止拖放轮询。"""
    widget._drop_closed = True
    fn = getattr(widget, "_drop_uninstall", None)
    if callable(fn):
        try:
            fn()
        except Exception:
            pass


def enable_windows_file_drop(widget, callback):
    """
    给 Tk 顶层窗口挂 Windows 原生 WM_DROPFILES：把 zip 拖到窗口任意位置即可载入。
    纯 ctypes 实现，不额外依赖 tkinterdnd2；非 Windows 直接跳过。

    注意：WM_DROPFILES 的窗口过程运行在 Tcl 的事件派发栈里，里面绝对不能调用
    Tk/Tcl 的 after、StringVar、Treeview 等 API（会重入 Tcl，Python 3.14 下会
    直接触发 PyEval_RestoreThread/GIL 致命错误，打包后表现为 0xc0000409 闪退）。
    窗口过程只把路径塞进线程安全队列，再由 Tk 主线程的 after 轮询取走。
    """
    if os.name != "nt":
        return False
    try:
        import ctypes
        import queue as queue_mod
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32
        if ctypes.sizeof(ctypes.c_void_p) == 8:
            set_long = user32.SetWindowLongPtrW
            get_long = user32.GetWindowLongPtrW
        else:
            set_long = user32.SetWindowLongW
            get_long = user32.GetWindowLongW
        set_long.restype = ctypes.c_void_p
        set_long.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
        get_long.restype = ctypes.c_void_p
        get_long.argtypes = [wintypes.HWND, ctypes.c_int]
        user32.GetParent.restype = wintypes.HWND
        user32.GetParent.argtypes = [wintypes.HWND]
        user32.CallWindowProcW.restype = ctypes.c_ssize_t
        user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND,
                                           ctypes.c_uint, wintypes.WPARAM,
                                           wintypes.LPARAM]
        shell32.DragAcceptFiles.restype = None
        shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
        shell32.DragQueryFileW.restype = wintypes.UINT
        shell32.DragQueryFileW.argtypes = [wintypes.HANDLE, wintypes.UINT,
                                           wintypes.LPWSTR, wintypes.UINT]
        shell32.DragFinish.restype = None
        shell32.DragFinish.argtypes = [wintypes.HANDLE]

        child = wintypes.HWND(widget.winfo_id())
        top = user32.GetParent(child)
        if not top:
            top = child
        targets = []
        for h in (top, child):
            v = int(getattr(h, "value", h) or 0)
            if v and v not in targets:
                targets.append(v)
        installed = getattr(widget, "_drop_wndprocs", None)
        if not isinstance(installed, dict):
            installed = {}
        if all(v in installed for v in targets):
            widget._drop_hwnd = top
            return True
        WM_DROPFILES = 0x0233
        WM_NCDESTROY = 0x0082
        GWLP_WNDPROC = -4

        WNDPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, wintypes.HWND,
                                     ctypes.c_uint, wintypes.WPARAM,
                                     wintypes.LPARAM)

        # 主线程轮询：窗口过程里只入队，所有 Tk 调用都回到这里做。
        q = getattr(widget, "_drop_queue", None)
        if q is None:
            q = queue_mod.Queue()
            widget._drop_queue = q
        widget._drop_callback = callback
        widget._drop_closed = False
        widget._drop_seen = getattr(widget, "_drop_seen", {})

        def _poll():
            if getattr(widget, "_drop_closed", False):
                return
            try:
                while True:
                    items = q.get_nowait()
                    cb = getattr(widget, "_drop_callback", None)
                    if cb:
                        try:
                            cb(items)
                        except Exception as ex:
                            print("DROP_CALLBACK_ERR:", ex)
            except queue_mod.Empty:
                pass
            except Exception as ex:
                print("DROP_POLL_ERR:", ex)
            try:
                widget._drop_poll_id = widget.after(120, _poll)
            except Exception:
                pass

        if not getattr(widget, "_drop_poll_id", None):
            _poll()

        def _restore_one(key, old_proc):
            try:
                shell32.DragAcceptFiles(wintypes.HWND(key), False)
                set_long(wintypes.HWND(key), GWLP_WNDPROC, old_proc)
            except Exception:
                pass
            installed.pop(key, None)

        def _uninstall():
            for key, (_proc, old_proc) in list(installed.items()):
                _restore_one(key, old_proc)
            installed.clear()

        widget._drop_uninstall = _uninstall

        def _make_proc(key, old_proc):
            old_val = int(getattr(old_proc, "value", old_proc) or 0)

            @WNDPROC
            def _proc(h, msg, wparam, lparam):
                if msg == WM_DROPFILES:
                    hdrop = int(wparam or 0)
                    now = time.time()
                    seen = getattr(widget, "_drop_seen", None)
                    if not isinstance(seen, dict):
                        seen = {}
                        widget._drop_seen = seen
                    for k in [k for k, t in seen.items() if now - t > 0.6]:
                        seen.pop(k, None)
                    if hdrop and hdrop in seen:
                        # 顶层和客户区都注册时可能收到同一条消息，只处理一次
                        return 0
                    if hdrop:
                        seen[hdrop] = now
                    paths = []
                    try:
                        count = shell32.DragQueryFileW(
                            wintypes.HANDLE(hdrop), 0xFFFFFFFF, None, 0)
                        for i in range(int(count)):
                            n = shell32.DragQueryFileW(
                                wintypes.HANDLE(hdrop), i, None, 0)
                            buf = ctypes.create_unicode_buffer(int(n) + 1)
                            shell32.DragQueryFileW(
                                wintypes.HANDLE(hdrop), i, buf, int(n) + 1)
                            if buf.value:
                                paths.append(buf.value)
                    finally:
                        shell32.DragFinish(wintypes.HANDLE(hdrop))
                    if paths:
                        try:
                            q.put_nowait(list(paths))
                        except Exception:
                            pass
                    return 0
                if msg == WM_NCDESTROY:
                    res = user32.CallWindowProcW(
                        old_proc, h, msg, wparam, lparam)
                    try:
                        _restore_one(key, old_proc)
                    except Exception:
                        pass
                    return res
                return user32.CallWindowProcW(
                    old_proc, h, msg, wparam, lparam)
            return _proc

        for v in targets:
            if v in installed:
                continue
            h = wintypes.HWND(v)
            old_proc = get_long(h, GWLP_WNDPROC)
            old_val = int(getattr(old_proc, "value", old_proc) or 0)
            if not old_val:
                continue
            proc = _make_proc(v, old_proc)
            new_proc = set_long(h, GWLP_WNDPROC,
                                ctypes.cast(proc, ctypes.c_void_p))
            if not new_proc:
                continue
            shell32.DragAcceptFiles(h, True)
            installed[v] = (proc, old_proc)
        # 必须保住回调对象，否则 Python 回收后窗口过程会崩
        widget._drop_wndprocs = installed
        widget._drop_hwnd = top
        return bool(installed)
    except Exception:
        return False


def main_gui(uitest=False):
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    root = tk.Tk()
    root.title("%s %s" % (APP_TITLE, APP_VERSION))
    _sw, _sh = root.winfo_screenwidth(), root.winfo_screenheight()
    _min_w = min(1000, max(760, _sw - 40))
    _min_h = min(700, max(560, _sh - 80))
    _w = min(1360, max(_min_w, _sw - 120))
    _h = min(900, max(_min_h, _sh - 120))
    if "--winsize" in sys.argv:
        try:
            _parts = sys.argv[sys.argv.index("--winsize") + 1].lower().split("x")
            _w = max(_min_w, min(int(_parts[0]), _sw - 40))
            _h = max(_min_h, min(int(_parts[1]), _sh - 80))
        except Exception:
            pass
    root.geometry("%dx%d+%d+%d" % (_w, _h, max(0, (_sw - _w) // 2),
                                   max(0, (_sh - _h) // 2 - 18)))
    root.minsize(_min_w, _min_h)

    style = ttk.Style()
    try:
        style.theme_use("vista")
    except Exception:
        pass
    font_ui = ("Microsoft YaHei UI", 10)
    style.configure(".", font=font_ui)
    style.configure("Treeview", rowheight=26, font=font_ui)
    style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 10, "bold"))

    settings, settings_err = load_settings()
    saved_out = settings["output_dir"]
    settings_warning = ""
    if saved_out and not os.path.isdir(saved_out):
        settings_warning = "上次的输出目录不存在：%s（本次先输出到源包目录）" % saved_out
        saved_out = ""
    state = {
        "path": None, "scan": None, "selected": set(),
        "outdir": saved_out or None,
        "running": False, "icon_data": None, "aliases": {},
        "auto_names": {},
        "auto_descs": {},
        "auto_avatar": bool(settings["auto_avatar"]),
        "avatar_root": settings["avatar_root"] or DEFAULT_AVATAR_ROOT,
        "merge_dir": settings.get("merge_dir") or None,
        "keep_selected_on_search": bool(settings.get("keep_selected_on_search", True)),
        "icon_sig": None, "thumbs": {}, "sort": None, "engine_code_by_disp": {},
        "sel_lbl": None, "busy_lbl": None,
    }
    log_q = queue.Queue()

    # -------- 顶部 --------
    top = ttk.Frame(root, padding=(12, 10, 12, 6))
    top.pack(fill="x")
    ttk.Label(top, text="语音包：").pack(side="left")
    path_var = tk.StringVar()
    path_entry = ttk.Entry(top, textvariable=path_var, font=font_ui)
    path_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

    def choose_file():
        p = filedialog.askopenfilename(
            title="选择语音包", filetypes=[("语音包 ZIP", "*.zip"), ("所有文件", "*.*")])
        if p:
            load_pack(p)

    def on_enter(event=None):
        p = path_var.get().strip().strip('"')
        if p and os.path.exists(p):
            load_pack(p)
        else:
            messagebox.showwarning(APP_TITLE, "路径不存在：\n%s" % p)

    ttk.Button(top, text="浏览…", command=choose_file).pack(side="left")
    ttk.Button(top, text="载入", command=on_enter).pack(side="left", padx=6)
    path_entry.bind("<Return>", on_enter)

    def on_drop_files(paths):
        if state.get("running"):
            messagebox.showinfo(APP_TITLE, "正在处理中，请等当前操作完成后再拖入。")
            return
        zips = [p for p in paths if p.lower().endswith(".zip") and os.path.isfile(p)]
        if not zips:
            messagebox.showwarning(
                APP_TITLE, "请拖入 .zip 语音包文件。\n文件夹或多个文件请先压缩/解压后再拖。")
            return
        if len(zips) > 1:
            try:
                log("拖入了 %d 个包，先载入第一个：%s" % (len(zips), os.path.basename(zips[0])))
                log("要合并多个包，请点「多选合并成一个包…」。")
            except Exception:
                pass
        path_var.set(zips[0])
        load_pack(zips[0])

    drop_hint = ttk.Label(root, text="拖放：正在启用…", foreground="#666")
    drop_hint.pack(fill="x", padx=16, pady=(0, 2))

    def install_drop(attempt=0):
        ok = enable_windows_file_drop(root, on_drop_files)
        drop_hint.config(
            text=("拖放：把 .zip 语音包直接拖进窗口即可载入" if ok
                  else "拖放不可用：请用「浏览…」选择 .zip 语音包"),
            foreground=("#1a6fb5" if ok else "#a33"))
        # Tk 在第一次显示时可能重建顶层窗口，隔几拍再挂一次，避免挂在旧 HWND 上
        if attempt < 3:
            root.after(400, lambda: install_drop(attempt + 1))

    root.after(80, install_drop)

    def _on_close():
        try:
            disable_windows_file_drop(root)
        except Exception:
            pass
        # 主窗口关闭时，先按同一套安全顺序收掉所有子对话框，
        # 避免直接 root.destroy() 连带销毁仍持有焦点的输入框。
        for w in list(root.winfo_children()):
            if isinstance(w, tk.Toplevel):
                safe_close_dialog(w)
        root.destroy()

    try:
        root.protocol("WM_DELETE_WINDOW", _on_close)
    except Exception:
        pass

    # -------- 中部：列表 + 预览 --------
    mid = ttk.LabelFrame(root, text="音色列表（点「选」列勾选，双击任意行编辑）", padding=8)
    mid.pack(fill="both", expand=True, padx=12, pady=(4, 6))

    info_lbl = ttk.Label(mid, text="尚未载入语音包", foreground="#555")
    info_lbl.pack(side="bottom", anchor="w", pady=(6, 0))

    # 检索条：窄窗口分两行，避免筛选项/计数/预览按钮被挤出屏幕
    filt = ttk.Frame(mid)
    filt.pack(side="top", fill="x", pady=(0, 4))
    filt1 = ttk.Frame(filt)
    filt1.pack(fill="x")
    filt2 = ttk.Frame(filt)
    filt2.pack(fill="x", pady=(3, 0))
    kw_var = tk.StringVar()
    keep_sel_var = tk.BooleanVar(value=state["keep_selected_on_search"])
    f_engine = tk.StringVar(value="全部")
    f_gender = tk.StringVar(value="全部")
    f_avatar = tk.StringVar(value="全部")
    f_model = tk.StringVar(value="全部")
    show_prev = tk.BooleanVar(value=(_w >= 1100 and _h >= 720))
    ttk.Label(filt1, text="搜索").pack(side="left")
    kw_entry = ttk.Entry(filt1, textvariable=kw_var, width=20)
    kw_entry.pack(side="left", padx=(4, 10))
    ttk.Label(filt1, text="标签名").pack(side="left")
    engine_combo = ttk.Combobox(filt1, textvariable=f_engine, width=16, state="readonly",
                                values=("全部",))
    engine_combo.pack(side="left", padx=(4, 10))
    count_lbl = ttk.Label(filt1, text="", foreground="#555")
    count_lbl.pack(side="left", padx=(6, 0))
    ttk.Checkbutton(filt1, text="搜索换词保留勾选", variable=keep_sel_var,
                    command=lambda: set_keep_selected()).pack(side="left", padx=(10, 0))
    ttk.Label(filt2, text="性别").pack(side="left")
    ttk.Combobox(filt2, textvariable=f_gender, width=6, state="readonly",
                 values=("全部", "女", "男", "未知")).pack(side="left", padx=(4, 10))
    ttk.Label(filt2, text="头像").pack(side="left")
    ttk.Combobox(filt2, textvariable=f_avatar, width=7, state="readonly",
                 values=("全部", "有头像", "无头像")).pack(side="left", padx=(4, 10))
    ttk.Label(filt2, text="模型").pack(side="left")
    ttk.Combobox(filt2, textvariable=f_model, width=7, state="readonly",
                 values=("全部", "缺模型", "正常")).pack(side="left", padx=(4, 10))
    ttk.Separator(filt2, orient="vertical").pack(side="left", fill="y", padx=(2, 8))
    def select_all_visible_click():
        visible = {it["key"] for it in visible_items()}
        if keep_sel_var.get():
            state["selected"].update(visible)
        else:
            state["selected"] = visible
        refresh_tree()

    def select_none_click():
        state["selected"] = set()
        refresh_tree()

    def invert_visible_click():
        visible = {it["key"] for it in visible_items()}
        if keep_sel_var.get():
            state["selected"].symmetric_difference_update(visible)
        else:
            state["selected"] = visible - state["selected"]
        refresh_tree()

    b1 = ttk.Button(filt2, text="全选", width=7, command=select_all_visible_click)
    b2 = ttk.Button(filt2, text="全不选", width=7, command=select_none_click)
    b3 = ttk.Button(filt2, text="反选", width=7, command=invert_visible_click)
    b4 = ttk.Button(filt2, text="全部音色转中文名", width=20,
                    command=lambda: do_name_library(force_all=True))
    for _b in (b1, b2, b3, b4):
        _b.pack(side="left", padx=(0, 6))

    def reset_filters(*_a):
        kw_var.set("")
        f_engine.set("全部")
        f_gender.set("全部")
        f_avatar.set("全部")
        f_model.set("全部")
        if not keep_sel_var.get():
            state["selected"].clear()
        refresh_tree()

    ttk.Button(filt1, text="清空", width=6, command=reset_filters).pack(side="right")
    ttk.Checkbutton(filt1, text="预览", variable=show_prev, style="Toolbutton",
                    command=lambda: (prev.grid() if show_prev.get() else prev.grid_remove())
                    ).pack(side="right", padx=(0, 8))

    _filter_job = {"id": None}

    def set_keep_selected():
        keep = bool(keep_sel_var.get())
        state["keep_selected_on_search"] = keep
        if not keep:
            state["selected"].clear()
            refresh_tree()
        try:
            persist_settings()
        except Exception:
            pass

    def schedule_filter(*_a):
        try:
            if _filter_job["id"]:
                root.after_cancel(_filter_job["id"])
        except Exception:
            pass

        def apply_search_filter():
            if not keep_sel_var.get():
                state["selected"].clear()
            refresh_tree()

        _filter_job["id"] = root.after(220, apply_search_filter)

    kw_var.trace_add("write", schedule_filter)
    for _cb in (engine_combo,):
        _cb.bind("<<ComboboxSelected>>", lambda e: refresh_tree())
    for _var in (f_gender, f_avatar, f_model):
        _var.trace_add("write", lambda *a: refresh_tree())

    body = ttk.Frame(mid)
    body.pack(fill="both", expand=True)
    body.columnconfigure(0, weight=1)
    body.rowconfigure(0, weight=1)

    prev = ttk.Frame(body, padding=(12, 0, 0, 0))
    prev.grid(row=0, column=1, sticky="ns")
    if not show_prev.get():
        prev.grid_remove()

    tree_wrap = ttk.Frame(body)
    tree_wrap.grid(row=0, column=0, sticky="nsew")
    tree_wrap.columnconfigure(0, weight=1)
    tree_wrap.rowconfigure(0, weight=1)
    prev.columnconfigure(0, weight=1)
    prev.rowconfigure(2, weight=1)
    prev_img = ttk.Label(prev, text="头像预览", anchor="center")
    prev_img.grid(row=0, column=0, pady=(6, 6))
    prev_txt_wrap = ttk.Frame(prev)
    prev_txt_wrap.grid(row=2, column=0, sticky="nsew")
    _prev_bg = ttk.Style().lookup("TFrame", "background") or root.cget("bg")
    prev_info = tk.Text(prev_txt_wrap, height=8, width=26, wrap="word", relief="flat",
                        borderwidth=0, highlightthickness=0, foreground="#555",
                        background=_prev_bg, font=("Microsoft YaHei UI", 9))
    prev_info.grid(row=0, column=0, sticky="nsew")
    prev_txt_wrap.columnconfigure(0, weight=1)
    prev_txt_wrap.rowconfigure(0, weight=1)
    prev_vsb = ttk.Scrollbar(prev_txt_wrap, orient="vertical", command=prev_info.yview)
    prev_vsb.grid(row=0, column=1, sticky="ns")
    prev_info.configure(yscrollcommand=prev_vsb.set, state="disabled")

    def set_prev_text(s):
        prev_info.configure(state="normal")
        prev_info.delete("1.0", "end")
        prev_info.insert("1.0", s)
        prev_info.configure(state="disabled")

    set_prev_text("选中一行查看")
    ttk.Button(prev, text="更换此音色头像…", command=lambda: do_replace_avatar()).grid(
        row=1, column=0, sticky="w", pady=(2, 8))

    cols = ("sel", "engine", "code", "name", "desc", "size")
    tree = ttk.Treeview(tree_wrap, columns=cols, show="tree headings", selectmode="browse",
                        height=6)
    heads = (("#0", "头像", 56, "center"), ("sel", "选", 44, "center"),
             ("engine", "标签名", 112, "center"), ("code", "ID / 代码", 180, "center"),
             ("name", "名称", 130, "w"), ("desc", "描述", 280, "w"),
             ("size", "模型占用", 90, "e"))
    for cid, text, width, anchor in heads:
        tree.heading(cid, text=text)
        tree.column(cid, width=width, anchor=anchor,
                    stretch=(cid in ("name", "desc")))
        if cid not in ("sel", "#0"):
            tree.heading(cid, command=lambda c=cid: sort_by(c))
    vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(tree_wrap, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")

    photo_refs = {}

    def image_from_bytes(data, box):
        if not data:
            return None
        try:
            if Image is not None:
                im = Image.open(io.BytesIO(data))
                im.load()
                im.thumbnail((box, box))
                if im.mode not in ("RGB", "RGBA"):
                    im = im.convert("RGBA")
                buf = io.BytesIO()
                im.save(buf, format="PNG")
                return tk.PhotoImage(data=base64.b64encode(buf.getvalue()).decode("ascii"))
            if data[:8] == b"\x89PNG\r\n\x1a\n" or data[:6] in (b"GIF87a", b"GIF89a"):
                img = tk.PhotoImage(data=base64.b64encode(data).decode("ascii"))
                f = max(1, int(max(img.width(), img.height()) / box))
                return img.subsample(f, f) if f > 1 else img
        except Exception:
            return None
        return None

    def item_of(key):
        for it in (state["scan"] or {}).get("items", []):
            if it["key"] == key:
                return it
        return None

    def _has_cjk(value):
        return any("\u4e00" <= ch <= "\u9fff" for ch in (value or ""))

    def library_entry_for(it):
        """按名称库返回完整条目；有备注别名时返回 None。"""
        if not it:
            return None
        key = it.get("key")
        if key and state.get("aliases", {}).get(key):
            return None
        name = it.get("name") or ""
        plat = platform_for_item(it)
        return NAME_LIB.lookup_entry("" if is_placeholder(name) else name,
                                     it.get("code") or "", plat)

    def library_name_for(it, ignore_alias=False):
        """按名称库给出一个候选中文名；已是中文、已有备注或查不到/有歧义时返回空。"""
        if not it:
            return ""
        key = it.get("key")
        if not ignore_alias and key and state.get("aliases", {}).get(key):
            return ""
        name = it.get("name") or ""
        if name and not is_placeholder(name) and _has_cjk(name):
            return ""
        entry = library_entry_for(it)
        return entry["name"] if entry else ""

    def rebuild_auto_names():
        auto = {}
        auto_desc = {}
        for it in (state["scan"] or {}).get("items", []):
            entry = library_entry_for(it)
            if not entry:
                continue
            name = it.get("name") or ""
            if not (name and not is_placeholder(name) and _has_cjk(name)):
                auto[it["key"]] = entry["name"]
            if entry.get("voice") or entry.get("desc"):
                auto_desc[it["key"]] = entry.get("desc") or entry.get("voice")
        state["auto_names"] = auto
        state["auto_descs"] = auto_desc
        return auto

    def clear_preview():
        prev_img.config(image="", text="头像预览")
        set_prev_text("选中一行查看")

    def show_preview(key):
        it = item_of(key)
        if not it:
            clear_preview()
            return
        alias = state.get("aliases", {}).get(key)
        auto = state.get("auto_names", {}).get(key)
        auto_desc = state.get("auto_descs", {}).get(key)
        lbl = it.get("engine_label") or ""
        if lbl and lbl != it["engine"]:
            lines = ["标签：%s（内部代码 %s）" % (lbl, it["engine"]), "ID：%s" % it["code"]]
        else:
            lines = ["标签：%s" % (it.get("engine_label") or it["engine"] or "（目录包）"),
                     "ID：%s" % it["code"]]
        lines.append("名称：%s" % (alias or auto or it["name"] or "（未配置）"))
        if alias and it["name"]:
            lines.append("包内：%s" % it["name"])
        elif auto and it["name"]:
            lines.append("包内：%s（名称库译名，未写入包）" % it["name"])
        if it["desc"]:
            lines.append("描述：%s" % it["desc"])
            if auto_desc and auto_desc != it["desc"]:
                lines.append("名称库描述：%s（未写入）" % auto_desc)
        elif auto_desc:
            lines.append("描述：%s（名称库译出，未写入包）" % auto_desc)
        if it["gender"] in ("0", "1"):
            lines.append("性别：%s" % ("女" if it["gender"] == "0" else "男"))
        if it.get("type"):
            tmap = {"0": "离线", "1": "在线", "2": "其它"}
            lines.append("类型：%s" % tmap.get(it["type"], it["type"]))
        if it.get("locale"):
            lines.append("语言：%s" % it["locale"])
        if it["speed"] or it["volume"]:
            lines.append("语速 %s / 音量 %s" % (it["speed"] or "-", it["volume"] or "-"))
        if it.get("pitch") or it.get("sampleRate"):
            lines.append("音调 %s / 采样率 %s" % (it.get("pitch") or "-",
                                             _rate_label(it.get("sampleRate")) or "-"))
        if it.get("shared_from"):
            lines.append("模型：与 %s 共用（本音色没有独立模型目录）" % it["shared_from"])
        elif it.get("type") == "1" and not it.get("files"):
            lines.append("模型：在线合成（不需要本地模型）")
        else:
            lines.append("模型：%d 个文件 / %s" % (it["files"], human_size(it["size"])))
        if not it["has_speaker"]:
            lines.append("该音色在 config 里没有条目")

        data = state.get("icon_data", {}).get(it.get("avatar_entry") or "")
        if not data:
            prev_img.config(image="", text="无头像")
            set_prev_text("\n".join(lines + ["", "包内没有对应头像图片"]))
            return
        img = image_from_bytes(data["data"], 104)
        if img is None:
            prev_img.config(image="", text="无法预览")
        else:
            prev_img.config(image=img, text="")
            photo_refs["__big__"] = img
        extra = ["", "头像：%s" % (data["entry"].rsplit("/", 1)[-1]),
                 "大小：%s" % human_size(data["size"])]
        if Image is not None:
            try:
                extra.append("尺寸：%dx%d" % Image.open(io.BytesIO(data["data"])).size)
            except Exception:
                pass
        set_prev_text("\n".join(lines + extra))

    def sort_by(col):
        cur = state.get("sort")
        rev = bool(cur and cur[0] == col and not cur[1])
        state["sort"] = (col, rev)
        refresh_tree()

    def _sort_value(it, col):
        if col == "engine":
            return (it.get("engine_label") or it.get("engine") or "").casefold()
        if col == "code":
            return (it.get("code") or "").casefold()
        if col == "name":
            return ((state.get("aliases", {}).get(it["key"])
                     or state.get("auto_names", {}).get(it["key"])
                     or it.get("name") or "")).casefold()
        if col == "desc":
            return (it.get("desc") or "").casefold()
        if col == "size":
            return it.get("size") or 0
        return ""

    def ensure_icons():
        scan = state["scan"]
        if not scan:
            return
        try:
            sig = (os.path.getmtime(scan["path"]), os.path.getsize(scan["path"]))
        except Exception:
            sig = None
        if state.get("icon_sig") == sig and state.get("icon_data") is not None:
            return
        icon_data, thumbs = {}, {}
        paths = sorted({it["avatar_entry"] for it in scan["items"] if it.get("avatar_entry")})
        if paths:
            try:
                with zipfile.ZipFile(scan["path"]) as z:
                    for it in scan["items"]:
                        e = it.get("avatar_entry")
                        if not e or e in icon_data:
                            continue
                        try:
                            data = z.read(e)
                        except Exception:
                            data = None
                        icon_data[e] = {"entry": e, "data": data, "size": len(data or b"")}
                        img = image_from_bytes(data, 22)
                        if img is not None:
                            thumbs[e] = img
            except Exception:
                pass
        state["icon_data"] = icon_data
        state["thumbs"] = thumbs
        state["icon_sig"] = sig

    def visible_items():
        scan = state["scan"]
        if not scan:
            return []
        items = list(scan["items"])
        kw = kw_var.get().strip().casefold()
        if kw:
            aliases = state.get("aliases", {})
            def hay(it):
                return " ".join((it.get("code") or "", it.get("name") or "",
                                 aliases.get(it["key"], ""), it.get("desc") or "",
                                 it.get("engine") or "", it.get("engine_label") or "")).casefold()
            items = [it for it in items if kw in hay(it)]
        eng = state.get("engine_code_by_disp", {}).get(f_engine.get())
        if eng:
            items = [it for it in items if it.get("engine") == eng]
        gsel = f_gender.get()
        if gsel != "全部":
            want = {"女": "0", "男": "1", "未知": ""}[gsel]
            items = [it for it in items if (it.get("gender") or "") == want]
        asel = f_avatar.get()
        if asel != "全部":
            has = asel == "有头像"
            thumbs = state.get("thumbs") or {}
            items = [it for it in items
                     if bool(it.get("avatar_entry") and it["avatar_entry"] in thumbs) == has]
        msel = f_model.get()
        if msel != "全部":
            missing = {it["key"] for it in missing_model_items(scan)}
            items = [it for it in items if (it["key"] in missing) == (msel == "缺模型")]
        if state.get("sort"):
            col, rev = state["sort"]
            items.sort(key=lambda it: _sort_value(it, col), reverse=rev)
        return items

    def update_sel_label():
        lbl = state.get("sel_lbl")
        if lbl is not None:
            try:
                lbl.config(text="已选 %d" % len(state["selected"]),
                           foreground="#0067b8" if state["selected"] else "#888")
            except Exception:
                pass

    def refresh_tree():
        tree.delete(*tree.get_children())
        clear_preview()
        scan = state["scan"]
        if not scan:
            info_lbl.config(text="尚未载入语音包", foreground="#555")
            return
        ensure_icons()
        # 改名/删条目后清掉失效的勾选，避免“已选 N”里混进不存在的 key
        valid_keys = {it["key"] for it in scan["items"]}
        state["selected"] = {k for k in state["selected"] if k in valid_keys}
        # 引擎下拉：显示名（代码）
        labels = scan.get("engine_labels") or {}
        disps = []
        mapping = {"全部": None}
        for e in scan.get("engines", []):
            disp = ("%s（%s）" % (labels[e], e)) if labels.get(e) else e
            disps.append(disp)
            mapping[disp] = e
        state["engine_code_by_disp"] = mapping
        engine_combo["values"] = ("全部",) + tuple(disps)
        if f_engine.get() not in mapping:
            f_engine.set("全部")

        items = visible_items()
        thumbs = state.get("thumbs") or {}
        aliases = state.get("aliases", {})
        autos = state.get("auto_names", {})
        for it in items:
            mark = "☑" if it["key"] in state["selected"] else "☐"
            name = aliases.get(it["key"]) or autos.get(it["key"]) or it["name"] or "（未配置）"
            kw = {}
            e = it.get("avatar_entry")
            if e and e in thumbs:
                kw["image"] = thumbs[e]
            else:
                kw["text"] = "无"
            size_txt = ("共用 %s" % it["shared_from"]) if it.get("shared_from") else human_size(it["size"])
            if it.get("type") == "1" and not it.get("files"):
                size_txt = "在线"
            tree.insert("", "end", iid=it["key"],
                        values=(mark, it.get("engine_label") or it["engine"] or "目录",
                                it["code"], name, it["desc"], size_txt), **kw)

        total = len(scan["items"])
        shown = len(items)
        count_lbl.config(text="显示 %d / %d" % (shown, total) if shown != total else "共 %d" % total)
        update_sel_label()
        if scan["mode"] == "config":
            engs = scan["engines"]
            eng_txt = ", ".join(engs[:6]) + (" 等 %d 个" % len(engs) if len(engs) > 6 else "")
            text = ("共 %d 个音色 · %d 个标签（%s）· 包内 %d 个文件 · 压缩包 %s · 头像 %d 张" % (
                total, len(engs), eng_txt,
                scan["entry_count"], human_size(scan["zip_size"]), scan["icon_count"]))
        elif scan["mode"] == "folder":
            text = ("共 %d 个音色（voices 目录）· 包内 %d 个文件 · 压缩包 %s · 头像 %d 张" % (
                total, scan["entry_count"], human_size(scan["zip_size"]),
                scan["icon_count"]))
        else:
            text = "未识别到音色结构，包内顶层：%s" % ", ".join(scan["top_entries"][:12])
        if shown != total:
            text = "筛选出 %d / %d 个 · " % (shown, total) + text.replace("共 %d 个音色" % total, "", 1).lstrip(" ·")
        info_lbl.config(text=text, foreground="#555" if scan["mode"] else "#b00")
        sel = tree.selection()
        if sel and sel[0] in tree.get_children():
            show_preview(sel[0])

    def toggle(key):
        if key in state["selected"]:
            state["selected"].discard(key)
        else:
            state["selected"].add(key)
        tree.set(key, "sel", "☑" if key in state["selected"] else "☐")
        update_sel_label()
        show_preview(key)

    def on_click(event):
        if tree.identify_region(event.x, event.y) != "cell":
            return
        if tree.identify_column(event.x) == "#1":
            row = tree.identify_row(event.y)
            if row:
                toggle(row)
                return "break"

    def on_dclick(event):
        row = tree.identify_row(event.y)
        if not row:
            return
        if tree.identify_column(event.x) == "#1":
            return "break"
        tree.selection_set(row)
        show_preview(row)
        do_edit(row)
        return "break"

    def on_select(event=None):
        sel = tree.selection()
        if sel:
            show_preview(sel[0])

    tree.bind("<Button-1>", on_click)
    tree.bind("<Double-1>", on_dclick)
    tree.bind("<<TreeviewSelect>>", on_select)

    # -------- 按钮区 --------
    ops = ttk.Frame(root, padding=(12, 0, 12, 2))
    ops.pack(fill="x")
    ops_a = ttk.Frame(ops)
    ops_a.pack(fill="x")
    ops_b = ttk.Frame(ops)
    ops_b.pack(fill="x", pady=(5, 0))

    def log(msg, level="info"):
        log_q.put((level, msg))

    def append_log(msg, tag=None):
        log_text.insert("end", msg + "\n", tag or ())
        log_text.see("end")

    def post(fn):
        """把界面更新排队到主线程执行，避免后台线程直接碰 Tk 控件。"""
        log_q.put(("__call__", fn))

    def set_busy(on, text=""):
        try:
            root.config(cursor="watch" if on else "")
        except Exception:
            pass
        lbl = state.get("busy_lbl")
        if lbl is not None:
            try:
                lbl.config(text=(text if on else ""))
            except Exception:
                pass

    def require_single_key():
        sel = tree.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "请先在列表里选中一个音色。")
            return None
        return sel[0]

    # 下拉项照 App 的中文写法显示，写回 config 时仍用数字
    GENDER_OPTS = ("女性", "男性")
    GENDER_MAP = {"0": "女性", "1": "男性"}
    TYPE_OPTS = ("离线", "在线", "其它")
    TYPE_MAP = {"0": "离线", "1": "在线", "2": "其它"}
    LOCALE_OPTS = ("zh-CN", "zh-TW", "yue-CN", "en-US", "ja-JP", "ko-KR")
    RATE_OPTS = ("8kHz", "16kHz", "24kHz", "32kHz", "44.1kHz", "48kHz")
    RATE_MAP = {"8000": "8kHz", "16000": "16kHz", "24000": "24kHz",
                "32000": "32kHz", "44100": "44.1kHz", "48000": "48kHz"}

    def _opt_key(text, mapping=None):
        t = (text or "").strip()
        if mapping:
            for k, v in mapping.items():
                if v == t:
                    return k
        if re.fullmatch(r"\d+", t):
            return t
        if mapping:
            return sorted(mapping)[0]
        return t

    def _opt_label(raw, mapping, opts, fallback):
        raw = (raw or "").strip()
        if raw in mapping:
            return mapping[raw]
        if raw in opts:
            return raw
        return raw if raw else fallback

    def _rate_key(text):
        """'24kHz' / '24k' / '24000' 都还原成 config 里的数字。"""
        t = (text or "").strip()
        for k, v in RATE_MAP.items():
            if v.lower() == t.lower():
                return k
        m = re.match(r"^([0-9.]+)\s*k(hz)?$", t, re.IGNORECASE)
        if m:
            try:
                return str(int(round(float(m.group(1)) * 1000)))
            except Exception:
                pass
        if re.fullmatch(r"\d+", t):
            return t
        return t

    def _rate_label(text):
        return RATE_MAP.get(_rate_key(text), text or "")

    def do_edit(key=None, is_new=False, on_close=None):
        scan = state["scan"]
        if not scan or scan["mode"] is None:
            messagebox.showwarning(APP_TITLE, "请先载入一个语音包 ZIP。")
            return
        if is_new:
            if scan["mode"] != "config":
                messagebox.showinfo(APP_TITLE, "老式目录包只能改备注名，无法新建配置条目。")
                return
            it = {"key": None,
                  "engine": (scan["engines"][0] if scan["engines"] else "bdetts"),
                  "code": "", "name": "", "desc": "", "gender": "0", "type": "0",
                  "locale": "zh-CN", "speed": "1.0", "volume": "2.0", "pitch": "1.0",
                  "sampleRate": "16000", "avatar": "", "avatar_entry": None,
                  "size": 0, "files": 0, "has_speaker": False}
            title = "新建音色"
        else:
            key = key or require_single_key()
            if not key:
                return
            it = item_of(key)
            if it is None:
                return
            title = "编辑【%s】" % (state.get("aliases", {}).get(key) or it["name"] or it["code"])

        staged = {"data": None, "name": None}
        dlg = tk.Toplevel(root)
        scan_labels = scan.get("engine_labels") or {}
        dlg.title("%s —— %s" % (title, (scan_labels.get(it["engine"]) or it["engine"]) or "目录包"))
        dlg.transient(root)
        dlg.grab_set()
        dlg.resizable(False, False)
        f = ttk.Frame(dlg, padding=16)
        f.pack(fill="both", expand=True)
        f.columnconfigure(1, weight=1)
        f.columnconfigure(3, weight=1)
        hint = {"foreground": "#888", "font": ("Microsoft YaHei UI", 9)}

        engine_var = tk.StringVar(value=it["engine"] or "bdetts")
        engine_labels = scan.get("engine_labels") or {}
        label_var = tk.StringVar(value=engine_labels.get(it["engine"] or "", ""))
        code_var = tk.StringVar(value=it["code"])
        name_var = tk.StringVar(value=it["name"])
        desc_var = tk.StringVar(value=it["desc"])
        param_var = tk.StringVar(value=it.get("param") or "")
        gender_var = tk.StringVar(value=_opt_label(it["gender"], GENDER_MAP, GENDER_OPTS, "女性"))
        type_var = tk.StringVar(value=_opt_label(it["type"], TYPE_MAP, TYPE_OPTS, "离线"))
        locale_var = tk.StringVar(value=it["locale"] or "zh-CN")
        speed_var = tk.StringVar(value=it["speed"] or "1.0")
        volume_var = tk.StringVar(value=it["volume"] or "2.0")
        pitch_var = tk.StringVar(value=it["pitch"] or "1.0")
        rate_var = tk.StringVar(value=RATE_MAP.get(it["sampleRate"] or "",
                                                  it["sampleRate"] or "16kHz"))
        alias_var = tk.StringVar(value=(state.get("aliases", {}).get(key, "") if key else ""))

        def lab(text, r, c, span=1):
            ttk.Label(f, text=text, foreground="#5b6b7c").grid(
                row=r, column=c, columnspan=span, sticky="w", pady=(9, 2), padx=(0, 10))

        def ent(r, c, var, span=1, width=26):
            e = ttk.Entry(f, textvariable=var, width=width)
            e.grid(row=r, column=c, columnspan=span, sticky="we", pady=(0, 2), padx=(0, 12))
            return e

        # 第 0 行：页签代码（config 的分组）+ 标签名（engines.yaml 的 name）
        lab("页签代码", 0, 0)
        if scan["mode"] == "config":
            eng_vals = list(dict.fromkeys(list(scan["engines"]) + [it["engine"] or "bdetts"]))
            eng_combo = ttk.Combobox(f, textvariable=engine_var, width=16,
                                     values=tuple(eng_vals))
            eng_combo.grid(row=0, column=1, sticky="we", pady=(0, 2), padx=(0, 12))
            lab("标签名", 0, 2)
            ttk.Entry(f, textvariable=label_var).grid(
                row=0, column=3, sticky="we", pady=(0, 2), padx=(0, 12))
        else:
            ttk.Label(f, text=it["engine"] or "（目录包）").grid(
                row=0, column=1, columnspan=3, sticky="w", pady=(0, 2), padx=(0, 12))

        lab("代号", 1, 0)
        code_entry = ent(1, 1, code_var)
        lab("语言", 1, 2)
        ttk.Combobox(f, textvariable=locale_var, width=18,
                     values=LOCALE_OPTS).grid(row=1, column=3, sticky="we",
                                              pady=(0, 2), padx=(0, 12))

        lab("名称", 2, 0)
        ent(2, 1, name_var, span=3)

        lab("性别", 3, 0)
        ttk.Combobox(f, textvariable=gender_var, width=18, values=GENDER_OPTS).grid(
            row=3, column=1, sticky="we", pady=(0, 2), padx=(0, 12))
        lab("类型", 3, 2)
        ttk.Combobox(f, textvariable=type_var, width=18, values=TYPE_OPTS).grid(
            row=3, column=3, sticky="we", pady=(0, 2), padx=(0, 12))

        lab("语速", 4, 0)
        ttk.Combobox(f, textvariable=speed_var, width=16, state="normal",
                     values=SPEED_PRESETS).grid(
            row=4, column=1, sticky="we", pady=(0, 2), padx=(0, 12))
        lab("音量", 4, 2)
        ent(4, 3, volume_var)

        lab("音调", 5, 0)
        ttk.Combobox(f, textvariable=pitch_var, width=16, state="normal",
                     values=PITCH_PRESETS).grid(
            row=5, column=1, sticky="we", pady=(0, 2), padx=(0, 12))
        lab("采样率", 5, 2)
        ttk.Combobox(f, textvariable=rate_var, width=18, values=RATE_OPTS).grid(
            row=5, column=3, sticky="we", pady=(0, 2), padx=(0, 12))

        lab("头像", 6, 0)
        av_box = ttk.Frame(f)
        av_box.grid(row=6, column=1, columnspan=3, sticky="we", pady=(0, 2), padx=(0, 12))
        av_thumb = ttk.Label(av_box, text="无头像", anchor="center", width=10)
        av_thumb.pack(side="left", padx=(0, 12))
        av_text = ttk.Frame(av_box)
        av_text.pack(side="left", fill="x", expand=True)
        av_name_lbl = ttk.Label(av_text, text=it["avatar"] or "未设置头像", foreground="#888",
                                font=("Microsoft YaHei UI", 9), wraplength=360, justify="left")
        av_name_lbl.pack(anchor="w")
        ttk.Button(av_text, text="选择头像图片…", command=lambda: pick_avatar()).pack(
            anchor="w", pady=(4, 0))

        lab("参数 param", 7, 0)
        ent(7, 1, param_var, span=3)

        lab("描述", 8, 0)
        ent(8, 1, desc_var, span=3)

        lab("备注名", 9, 0)
        ent(9, 1, alias_var, span=3)

        note_row = 10
        if is_new:
            ttk.Label(f, text="新建只写 config 条目；模型文件请在 MultiTTS 里按标签页要求放好",
                      wraplength=780, justify="left", **hint).grid(
                          row=note_row, column=0, columnspan=4, sticky="w", pady=(10, 0))
            note_row += 1
        elif not it["has_speaker"]:
            ttk.Label(f, text="这个 ID 在 config 里还没有条目，确认时会自动新增一条 Speaker 配置",
                      foreground="#b06", wraplength=780, justify="left",
                      font=("Microsoft YaHei UI", 9)).grid(
                          row=note_row, column=0, columnspan=4, sticky="w", pady=(10, 0))
            note_row += 1
        if scan["mode"] == "config" and not is_new:
            ttk.Label(f, text="标签名 = App 顶部页签文字（engines.yaml 的 name）。"
                              "换页签代码＝把音色搬到那个页签，模型和头像一起搬；"
                              "改代号会同步改名模型文件和同名头像。"
                              "在线 param 由平台决定：微软/剪映通常就是发音人代号；"
                              "讯飞配音是数字发音人 ID 或 @style（配 extendUI 选风格）。",
                      wraplength=780, justify="left", **hint).grid(
                          row=note_row, column=0, columnspan=4, sticky="w", pady=(6, 0))
            note_row += 1

        def show_thumb(data, label):
            if not data:
                av_thumb.config(image="", text="无头像")
                return
            img = image_from_bytes(data, 84)
            if img is None:
                av_thumb.config(image="", text="无法预览")
                return
            av_thumb.config(image=img, text="")
            photo_refs["__dlg__"] = img

        pil = state.get("icon_data", {}).get(it.get("avatar_entry") or "")
        if pil and pil.get("data"):
            show_thumb(pil["data"], it["avatar"])

        def pick_avatar():
            p = filedialog.askopenfilename(
                title="选择头像图片", parent=dlg,
                filetypes=[("图片", "*.png *.jpg *.jpeg *.gif *.webp *.bmp"), ("所有文件", "*.*")])
            if not p:
                return
            try:
                with open(p, "rb") as fh:
                    raw = fh.read()
                payload, ext = prepare_avatar(raw, os.path.splitext(p)[1])
            except Exception as e:
                messagebox.showerror(APP_TITLE, "这张图片无法使用：%s" % e, parent=dlg)
                return
            name = (it["avatar"].rsplit("/", 1)[-1] if it["avatar"] else "")
            if not name or os.path.splitext(name)[1].lower() != ext:
                name = (code_var.get().strip() or "avatar") + ext
            staged["data"] = payload
            staged["name"] = name
            av_name_lbl.config(text="待写入：%s（%s）" % (name, human_size(len(payload))))
            show_thumb(payload, name)

        diff_var = tk.BooleanVar(value=True)
        bar = ttk.Frame(f)
        bar.grid(row=note_row, column=0, columnspan=4, sticky="e", pady=(18, 0))

        def do_confirm():
            code = code_var.get().strip()
            if not code:
                messagebox.showwarning(APP_TITLE, "代号不能为空。", parent=dlg)
                code_entry.focus_set()
                return
            if not re.fullmatch(r"[A-Za-z0-9_\-\.]+", code):
                messagebox.showwarning(APP_TITLE, "代号只能用字母、数字、下划线、短横线、点。", parent=dlg)
                return
            engine = (engine_var.get().strip() if scan["mode"] == "config"
                      else (it["engine"] or ""))
            if not engine:
                messagebox.showwarning(APP_TITLE, "页签代码不能为空。", parent=dlg)
                return
            if not re.fullmatch(r"[A-Za-z0-9_\-\.]+", engine):
                messagebox.showwarning(APP_TITLE, "页签代码只能用字母、数字、下划线、短横线、点。", parent=dlg)
                return
            label_val = label_var.get().strip() if scan["mode"] == "config" else ""
            old_label = ((scan.get("engine_labels") or {}).get(engine, "")
                         if scan["mode"] == "config" else "")
            if old_label and not label_val:
                messagebox.showwarning(
                    APP_TITLE, "标签名不能为空。\n\n"
                               "要清空这个页签的显示名，请直接改 engines.yaml 的 name；"
                               "这里留空不会保存。", parent=dlg)
                return
            alias_val = alias_var.get().strip()
            old_alias = ((state.get("aliases") or {}).get(key, "") if key else "")
            if not is_new and engine != (it["engine"] or ""):
                known = set(scan.get("engines") or []) | {"bdetts", "sougou", "isstts"}
                if engine not in known and not messagebox.askyesno(
                        APP_TITLE,
                        "页签代码不是显示名，而是 MultiTTS 的引擎代码。\n\n"
                        "代码 %s 如果 MultiTTS 里没有对应引擎驱动，"
                        "导入后可能不显示，或能显示但没声音。\n"
                        "同一个 bdetts 代码下的音色，也不能靠改代码拆成两个页签。\n\n"
                        "仍要按这个新代码保存吗？" % engine,
                        parent=dlg):
                    return

            fields = {
                "name": name_var.get().strip(),
                "desc": desc_var.get().strip(),
                "gender": _opt_key(gender_var.get(), GENDER_MAP),
                "type": _opt_key(type_var.get(), TYPE_MAP),
                "locale": locale_var.get().strip(),
                "speed": speed_var.get().strip(),
                "volume": volume_var.get().strip(),
                "pitch": pitch_var.get().strip(),
                "sampleRate": _rate_key(rate_var.get()),
            }
            param_val = param_var.get().strip()
            if param_val != (it.get("param") or "").strip():
                fields["param"] = param_val
            if fields["type"] == "1" and not param_val:
                if (it.get("param") or "").strip():
                    messagebox.showwarning(
                        APP_TITLE, "在线音色的 param 不能清空；"
                                   "微软/剪映改第一段代号，讯飞填数字 ID 或 @style。",
                        parent=dlg)
                    return
                if engine in ONLINE_ENGINES and not messagebox.askyesno(
                        APP_TITLE, "这是在线音色，但 param 是空的。\n\n"
                                   "MultiTTS 可能能显示、点试听却没声音。仍要保存吗？",
                        parent=dlg):
                    return

            if diff_var.get() and not is_new:
                names = {"name": "名称", "desc": "描述", "gender": "性别", "type": "类型",
                         "locale": "语言", "speed": "语速", "volume": "音量",
                         "pitch": "音调", "sampleRate": "采样率", "param": "参数"}
                diffs = []
                for k, new in fields.items():
                    old = (it.get(k) or "").strip()
                    if (new or "") != old:
                        diffs.append("· %s：%s → %s" % (names.get(k, k), old or "（空）", new or "（空）"))
                if code != it["code"]:
                    diffs.append("· 代号：%s → %s（模型/头像文件名一起改）" % (it["code"], code))
                if engine != (it["engine"] or ""):
                    diffs.append("· 页签代码：%s → %s（模型/头像搬到新页签目录）" % (
                        it["engine"] or "目录", engine))
                old_label = (scan.get("engine_labels") or {}).get(engine, "")
                if label_val and label_val != old_label:
                    diffs.append("· 标签名：%s → %s" % (old_label or "（空）", label_val))
                if alias_val != old_alias:
                    diffs.append("· 备注名：%s → %s" % (old_alias or "（空）", alias_val or "（空）"))
                if staged["data"]:
                    diffs.append("· 头像：%s → %s" % (
                        it.get("avatar") or "（无）", staged["name"] or "新头像"))
                if diffs and not messagebox.askyesno(
                        APP_TITLE, "这次会做这些改动：\n\n%s\n\n确认写入？" % "\n".join(diffs), parent=dlg):
                    return
                if not diffs:
                    append_log("%s 没有字段变化" % code)
                    safe_close_dialog(dlg)
                    return

            aliases = dict(state.get("aliases", load_names(scan["path"])))
            msgs = []
            cur_key = key
            try:
                backup_file(scan["path"])
                engine_now = engine
                if is_new:
                    for other in scan["items"]:
                        if other["engine"] == engine and other["code"].lower() == code.lower():
                            raise ValueError("页签 %s 下已经有代号 %s 了" % (engine, code))
                    add_fields = {k: v for k, v in fields.items() if v != ""}
                    _, n, added = save_speaker(scan["path"], engine, code, add_fields,
                                              allow_add=True)
                    msgs.append("已新增 %s / %s，写入 %d 个字段" % (engine, code, n))
                    cur_key = "%s\u001f%s" % (engine, code)
                else:
                    if code != it["code"]:
                        r = rename_speaker_code(scan["path"], it["engine"], it["code"], code)
                        msgs.append("代号 %s → %s（改名模型文件 %d 个）" % (
                            it["code"], code, len(r["renamed_files"])))
                        new_key = "%s\u001f%s" % (it["engine"], code)
                        if key in aliases:
                            aliases[new_key] = aliases.pop(key)
                        cur_key = new_key
                    if engine_now != it["engine"]:
                        mv = move_speaker_engine(scan["path"], it["engine"], code, engine_now)
                        msgs.append("移到页签 %s（搬文件 %d 个）" % (
                            engine_now, len(mv["moved_files"])))
                        if not mv["config"]:
                            msgs.append("它原本没有配置条目，只搬了模型文件")
                        cur_key = "%s\u001f%s" % (engine_now, code)
                        if key in aliases:
                            aliases[cur_key] = aliases.pop(key)
                    changes = {}
                    for k, v in fields.items():
                        if v != (it.get(k) or "").strip():
                            changes[k] = v
                    if changes:
                        _, n, added = save_speaker(
                            scan["path"], engine_now, code, changes,
                            allow_add=not it["has_speaker"])
                        msgs.append("写入 config %d 处%s" % (
                            n, "（新增条目）" if added else "（" + "、".join(changes) + "）"))
                    else:
                        msgs.append("字段无变化")

                if staged["data"]:
                    target = staged["name"]
                    if not target:
                        target = (code + ".png")
                    if scan["mode"] == "config":
                        entry = replace_avatar(scan["path"], engine_now, code,
                                               staged["data"], target)
                    else:
                        entry = replace_icon_folder(scan["path"], code, staged["data"])
                    msgs.append("头像写入 %s" % entry)

                if label_val:
                    old_label = (scan.get("engine_labels") or {}).get(engine_now, "")
                    if label_val != old_label:
                        update_engine_label(scan["path"], engine_now, label_val)
                        msgs.append("标签名改成「%s」" % label_val)

                if cur_key:
                    if alias_val:
                        aliases[cur_key] = alias_val
                    else:
                        aliases.pop(cur_key, None)
                    save_names(scan["path"], aliases)
            except Exception as e:
                messagebox.showerror(APP_TITLE, "保存失败：%s" % e, parent=dlg)
                return

            if key and cur_key and key != cur_key and key in state["selected"]:
                state["selected"].discard(key)
                state["selected"].add(cur_key)
            safe_close_dialog(dlg)
            state["scan"] = scan_pack(scan["path"])
            state["aliases"] = load_names(scan["path"])
            refresh_tree()
            if cur_key and cur_key in tree.get_children():
                tree.selection_set(cur_key)
                tree.see(cur_key)
                show_preview(cur_key)
            append_log("已保存 %s：%s" % (code, "；".join(msgs)), "ok")

        ttk.Button(bar, text="确认", command=do_confirm).pack(side="right", padx=(8, 0))
        ttk.Button(bar, text="取消", command=lambda: safe_close_dialog(dlg)).pack(side="right")
        if not is_new:
            ttk.Checkbutton(bar, text="保存前预览改动", variable=diff_var).pack(
                side="left", padx=(0, 8))
            ttk.Button(bar, text="另存为新音色", command=lambda: (safe_close_dialog(dlg),
                                                         do_edit(is_new=True))).pack(side="left")
        dlg.update_idletasks()
        fit_dialog(dlg, dlg.winfo_reqwidth(), dlg.winfo_reqheight() + 24, root)
        dlg.lift()
        code_entry.focus_set()
        if on_close:
            def _notify_closed(event=None):
                if event is not None and event.widget is not dlg:
                    return
                try:
                    root.after_idle(on_close)
                except Exception:
                    pass
            dlg.bind("<Destroy>", _notify_closed, add="+")

    def do_replace_avatar():
        scan = state["scan"]
        if not scan or scan["mode"] is None:
            messagebox.showwarning(APP_TITLE, "请先载入一个语音包 ZIP。")
            return
        key = require_single_key()
        if not key:
            return
        it = item_of(key)
        p = filedialog.askopenfilename(
            title="选择新的头像图片（%s / %s）" % (it["engine"], it["code"]),
            filetypes=[("图片", "*.png *.jpg *.jpeg *.gif *.webp *.bmp"), ("所有文件", "*.*")])
        if not p:
            return
        try:
            with open(p, "rb") as fh:
                data = fh.read()
        except Exception as e:
            messagebox.showerror(APP_TITLE, "读取图片失败：%s" % e)
            return
        if not data:
            messagebox.showerror(APP_TITLE, "图片是空文件。")
            return

        ext = (os.path.splitext(it["avatar"] or "")[1] or os.path.splitext(p)[1] or ".png").lower()
        if ext not in IMAGE_EXTS:
            ext = ".png"
        if Image is not None:
            try:
                im = Image.open(io.BytesIO(data))
                im.load()
                if max(im.size) > 512:
                    im.thumbnail((512, 512))
                buf = io.BytesIO()
                im.save(buf, format="PNG")
                data = buf.getvalue()
            except Exception as e:
                messagebox.showerror(APP_TITLE, "这张图片无法解析：%s" % e)
                return

        payload = encode_image(data, ext)
        target_name = (it["avatar"].rsplit("/", 1)[-1] if it["avatar"] else "") or (it["code"] + ext)
        if not messagebox.askyesno(
                APP_TITLE, "写入头像：\n%s/avatar/%s\n（%s，%s）\n\n原包会先备份 .bak，继续？" % (
                    it["engine"] or "目录", target_name, human_size(len(payload)),
                    "config 的 avatar 字段会同步" if scan["mode"] == "config" else "目录包只写图片")):
            return

        try:
            backup_file(scan["path"])
            if scan["mode"] == "config":
                entry = replace_avatar(scan["path"], it["engine"], it["code"], payload, target_name)
            else:
                entry = replace_icon_folder(scan["path"], it["code"], payload)
        except Exception as e:
            messagebox.showerror(APP_TITLE, "写入失败：%s" % e)
            return

        state["scan"] = scan_pack(scan["path"])
        refresh_tree()
        if key in tree.get_children():
            tree.selection_set(key)
            show_preview(key)
        append_log("已更换 %s 的头像 → %s，%s" % (it["code"], entry, human_size(len(payload))), "ok")

    def out_path(src, suffix):
        d = state["outdir"] or os.path.dirname(src)
        base = os.path.splitext(os.path.basename(src))[0]
        return os.path.join(d, "%s%s.zip" % (base, suffix))

    def run_async(fn, busy_text="处理中，请稍候…"):
        if state["running"]:
            messagebox.showinfo(APP_TITLE, "正在处理中，请稍候…")
            return
        state["running"] = True
        set_busy(True, busy_text)
        for b in action_buttons:
            try:
                b.config(state="disabled")
            except Exception:
                pass

        def worker():
            try:
                fn()
            except Exception as e:
                log("失败：%s" % e, "err")
            finally:
                log_q.put(("__done__", None))

        threading.Thread(target=worker, daemon=True).start()

    def fill_export_avatars(path):
        """导出后给没头像的音色按性别配图；返回 (补了几个, 素材库张数)。"""
        if not state.get("auto_avatar"):
            return 0, 0
        root_dir = state.get("avatar_root") or DEFAULT_AVATAR_ROOT
        try:
            pool = build_avatar_pool(root_dir)
        except Exception as e:
            log("头像素材库读取失败：%s" % e, "warn")
            return 0, 0
        items = pool.get("items") or []
        if not items:
            return 0, 0
        try:
            got = autofill_avatars(path, items)
        except Exception as e:
            log("补头像失败：%s" % e, "warn")
            return 0, len(items)
        return len(got), len(items)

    def do_drop():
        scan = state["scan"]
        if not scan or scan["mode"] is None:
            messagebox.showwarning(APP_TITLE, "请先载入语音包。")
            return
        if not state["selected"]:
            messagebox.showinfo(APP_TITLE, "还没有勾选任何音色。")
            return
        if len(state["selected"]) >= len(scan["items"]):
            messagebox.showerror(APP_TITLE, "不能删掉全部音色，至少保留一个。")
            return
        src = scan["path"]
        dst = out_path(src, "_精简")
        if os.path.exists(dst) and not messagebox.askyesno(APP_TITLE, "输出文件已存在，覆盖？\n%s" % dst):
            return
        drop = sorted(state["selected"])
        remaining = [it for it in scan["items"] if it["key"] not in set(drop)]
        label_map = export_engine_label_map(remaining)
        if not messagebox.askyesno(
                APP_TITLE, "将从新包删除 %d 个音色，原包不动，继续？\n\n%s" % (
                    len(drop), "\n".join("· %s / %s" % (item_of(k)["engine"], item_of(k)["code"])
                                         for k in drop[:8]) + ("\n… 还有 %d 个" % (len(drop) - 8)
                                                               if len(drop) > 8 else ""))):
            return
        log("开始精简：删除 %d 个音色" % len(drop))

        def job():
            # 只读源包、另存新包，不需要 .bak；避免 100MB+ 包每次导出都复制一份
            r = build_pack(src, dst, drop_keys=drop, engine_labels=label_map)
            n, total = fill_export_avatars(r["output"])
            log("完成：%s" % r["output"])
            if label_map:
                log("输出标签名：%s" % "；".join("%s=%s" % (k, v) for k, v in label_map.items()))
            if n:
                log("按性别/年龄感补了 %d 个头像（素材库 %d 张）" % (n, total))
            log("剩余音色 %d 个，包内剩余文件 %d 个" % (
                len(r["scan"]["items"]), r["scan"]["entry_count"]))

        run_async(job)

    def do_drop_one(key):
        scan = state["scan"]
        if not scan or scan["mode"] is None:
            messagebox.showwarning(APP_TITLE, "请先载入语音包。")
            return
        it = item_of(key)
        if not it:
            messagebox.showinfo(APP_TITLE, "没有找到这个音色。")
            return
        if len(scan["items"]) <= 1:
            messagebox.showerror(APP_TITLE, "不能删掉最后一个音色，至少保留一个。")
            return
        src = scan["path"]
        dst = out_path(src, "_精简")
        if os.path.exists(dst) and not messagebox.askyesno(
                APP_TITLE, "输出文件已存在，覆盖？\n%s" % dst):
            return
        label = "%s / %s" % (it.get("engine") or "（目录包）", it.get("code") or "")
        if not messagebox.askyesno(
                APP_TITLE, "从新包删除这个音色？\n%s\n名称：%s\n\n原包不改动。"
                           % (label, state.get("aliases", {}).get(key) or it.get("name") or "（未配置）")):
            return
        log("开始精简：删除 %s" % label)
        remaining = [x for x in scan["items"] if x["key"] != key]
        label_map = export_engine_label_map(remaining)

        def job():
            # 只读源包、另存新包，不需要 .bak
            r = build_pack(src, dst, drop_keys=[key], engine_labels=label_map)
            n, total = fill_export_avatars(r["output"])
            log("完成：%s" % r["output"])
            if label_map:
                log("输出标签名：%s" % "；".join("%s=%s" % (k, v) for k, v in label_map.items()))
            if n:
                log("按性别/年龄感补了 %d 个头像（素材库 %d 张）" % (n, total))
            log("剩余音色 %d 个，包内剩余文件 %d 个" % (
                len(r["scan"]["items"]), r["scan"]["entry_count"]))

        run_async(job)

    def do_keep():
        scan = state["scan"]
        if not scan or scan["mode"] is None:
            messagebox.showwarning(APP_TITLE, "请先载入语音包。")
            return
        if not state["selected"]:
            messagebox.showinfo(APP_TITLE, "还没有勾选任何音色。")
            return
        src = scan["path"]
        keep = sorted(state["selected"])
        chosen_items = [item_of(key) for key in keep if item_of(key)]
        labels = []
        for it in chosen_items:
            label = (it.get("engine_label") or it.get("engine") or "").strip()
            if label and label not in labels:
                labels.append(label)
        label_map = export_engine_label_map(chosen_items)
        dst = os.path.join(
            state["outdir"] or os.path.dirname(src),
            selection_export_name(src, labels, len(keep)))
        if os.path.exists(dst) and not messagebox.askyesno(APP_TITLE, "输出文件已存在，覆盖？\n%s" % dst):
            return
        if not messagebox.askyesno(
                APP_TITLE, "把勾选的 %d 个音色导出为一个新包？\n"
                           "新包只包含这 %d 个音色，未勾选的音色不会带入；原包不改动。\n\n"
                           "输出标签名：%s\n输出文件名：%s"
                           % (len(keep), len(keep),
                              "、".join("%s=%s" % (k, v) for k, v in label_map.items()) or "（不修改）",
                              os.path.basename(dst))):
            return
        log("开始导出勾选为一个新包：%d 个音色 → %s" % (
            len(keep), os.path.basename(dst)))

        def job():
            # 只读源包、另存新包，不需要 .bak
            r = build_pack(src, dst, keep_keys=keep, engine_labels=label_map)
            n, total = fill_export_avatars(r["output"])
            if n:
                log("按性别/年龄感补了 %d 个头像（素材库 %d 张）" % (n, total))
            if label_map:
                log("输出标签名：%s" % "；".join("%s=%s" % (k, v) for k, v in label_map.items()))
            log("完成：%s（剩余 %d 个音色）" % (r["output"], len(scan_pack(r["output"])["items"])))

        run_async(job)

    def do_extract():
        scan = state["scan"]
        if not scan or scan["mode"] is None:
            messagebox.showwarning(APP_TITLE, "请先载入语音包。")
            return
        if not state["selected"]:
            messagebox.showinfo(APP_TITLE, "还没有勾选要提取的音色。")
            return
        src = scan["path"]
        keys = sorted(state["selected"])
        if len(keys) > 1 and not messagebox.askyesno(
                APP_TITLE, "把勾选的 %d 个音色分别导出？\n"
                           "每个音色各生成一个独立 zip，共 %d 个，保存到输出目录。"
                           % (len(keys), len(keys))):
            return
        log("开始逐个导出：%d 个音色，各一个包" % len(keys))

        def job():
            # 只读源包、逐个另存单音色包，不需要 .bak
            outdir = state["outdir"] or os.path.dirname(src)
            for k in keys:
                it = item_of(k)
                alias = state.get("aliases", {}).get(k, "")
                stem = extract_pack_stem(it, alias)
                dst = _unique_output(os.path.join(outdir, stem + ".zip"))
                label_map = export_engine_label_map([it])
                r = build_pack(src, dst, keep_keys=[k], engine_labels=label_map)
                n, total = fill_export_avatars(r["output"])
                names = state.get("aliases", {})
                if names.get(k):
                    save_names(dst, {r["scan"]["items"][0]["key"] if r["scan"]["items"] else k:
                                     names[k]})
                log("已生成 %s" % os.path.basename(r["output"]))
                if label_map:
                    log("  输出标签名：%s" % "、".join(label_map.values()))
                if n:
                    log("  按性别/年龄感补了 %d 个头像（素材库 %d 张）" % (n, total))

        run_async(job)

    def do_restore():
        scan = state["scan"]
        if not scan:
            messagebox.showwarning(APP_TITLE, "请先载入语音包。")
            return
        src = scan["path"]
        if not os.path.exists(src + ".bak"):
            messagebox.showinfo(APP_TITLE, "没有找到 .bak 备份。")
            return
        if not messagebox.askyesno(APP_TITLE, "用 .bak 覆盖当前包？\n%s" % src):
            return

        def job():
            restore_backup(src)
            log("已恢复：%s" % src)
            def apply():
                state["scan"] = scan_pack(src)
                state["aliases"] = load_names(src)
                state["selected"] = set()
                refresh_tree()
            post(apply)

        run_async(job)

    def do_engines():
        scan = state["scan"]
        if not scan or scan["mode"] != "config":
            messagebox.showinfo(APP_TITLE, "标签管理用在 MultiTTS 配置包上（有 config.yaml 的那种）。")
            return
        dlg = tk.Toplevel(root)
        dlg.title("标签管理（App 顶部的页签）")
        dlg.transient(root)
        fit_dialog(dlg, 760, 620, root)
        top = ttk.Frame(dlg, padding=(12, 10, 12, 4))
        top.pack(fill="x")
        ttk.Label(top, text="标签名 = App 顶部页签文字（engines.yaml 的 name），双击上方一行改名；"
                            "下方音色双击打开编辑，右键可改所属标签。\n"
                            "标签名不是音色标签：同一个内部代码（如 bdetts）只能有一个页签，改名拆不出第二个页签。\n"
                            "要批量改音色名称 / 描述，请回主列表勾选音色，用「批量工具 → 批量改音色信息…」。",
                  wraplength=720).pack(anchor="w")

        def attach_entry_menu(entry):
            """给输入框加右键菜单，避免只能靠快捷键粘贴。"""
            menu = tk.Menu(entry, tearoff=0)
            menu.add_command(label="剪切", command=lambda: entry.event_generate("<<Cut>>"))
            menu.add_command(label="复制", command=lambda: entry.event_generate("<<Copy>>"))
            menu.add_command(label="粘贴", command=lambda: entry.event_generate("<<Paste>>"))
            menu.add_separator()
            menu.add_command(label="全选", command=lambda: entry.selection_range(0, "end"))
            menu.add_command(label="清空", command=lambda: entry.delete(0, "end"))

            def popup(event):
                try:
                    entry.focus_set()
                    menu.tk_popup(event.x_root, event.y_root)
                finally:
                    try:
                        menu.grab_release()
                    except Exception:
                        pass

            entry.bind("<Button-3>", popup)
            entry.bind("<Control-a>", lambda e: (entry.selection_range(0, "end"), "break")[1])
            entry.bind("<Control-A>", lambda e: (entry.selection_range(0, "end"), "break")[1])

        def ask_tag_name(parent, code, initial):
            """带右键粘贴的标签名输入框，替换系统 simpledialog 的英文 OK/Cancel。"""
            box = tk.Toplevel(parent)
            box.title("改标签名")
            box.transient(parent)
            box.resizable(False, False)
            result = {"value": None}
            body = ttk.Frame(box, padding=(14, 12, 14, 10))
            body.pack(fill="both", expand=True)
            ttk.Label(body, text="「%s」在 App 顶部显示成：" % code).pack(anchor="w")
            var = tk.StringVar(value=initial or "")
            ent = ttk.Entry(body, textvariable=var, width=48)
            ent.pack(fill="x", pady=(8, 2))
            attach_entry_menu(ent)
            ttk.Label(body, text="可右键剪切 / 复制 / 粘贴，或按 Ctrl+A 全选；只改显示名，不拆分同一内部代码的音色。",
                      foreground="#666", wraplength=420).pack(anchor="w", pady=(0, 8))

            def ok():
                new = var.get().strip()
                if not new:
                    messagebox.showwarning(APP_TITLE, "标签名不能为空。", parent=box)
                    return
                result["value"] = new
                safe_close_dialog(box)

            def cancel():
                safe_close_dialog(box)

            bf = ttk.Frame(body)
            bf.pack(fill="x", pady=(4, 0))
            ttk.Button(bf, text="确定", command=ok).pack(side="left")
            ttk.Button(bf, text="取消", command=cancel).pack(side="right")
            box.bind("<Return>", lambda e: ok())
            box.bind("<Escape>", lambda e: cancel())
            box.protocol("WM_DELETE_WINDOW", cancel)
            fit_dialog(box, 500, 250, parent)
            ent.focus_set()
            ent.selection_range(0, "end")
            box.grab_set()
            parent.wait_window(box)
            return result["value"]

        body = ttk.Frame(dlg, padding=(12, 4, 12, 4))
        body.pack(fill="both", expand=True)
        tv = ttk.Treeview(body, columns=("label", "code", "n"), show="headings", height=8)
        for col, text, width in (("label", "标签名", 320),
                                 ("code", "内部代码（config 分组）", 240),
                                 ("n", "音色数", 80)):
            tv.heading(col, text=text)
            tv.column(col, width=width, anchor="w" if col != "n" else "center")
        sb = ttk.Scrollbar(body, command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        vf = ttk.LabelFrame(dlg, text="主列表已勾选的音色（0，双击编辑 / 右键改标签）", padding=(8, 4))
        vf.pack(fill="x", padx=12, pady=(4, 2))
        voice_tv = ttk.Treeview(vf, columns=("name", "code", "label"),
                                show="headings", height=4)
        for col, text, width in (("name", "音色名", 300),
                                 ("code", "代号", 220),
                                 ("label", "标签名", 220)):
            voice_tv.heading(col, text=text)
            voice_tv.column(col, width=width, anchor="w")
        vsb = ttk.Scrollbar(vf, command=voice_tv.yview)
        voice_tv.configure(yscrollcommand=vsb.set)
        voice_tv.pack(side="left", fill="x", expand=True)
        vsb.pack(side="right", fill="y")
        voice_engines = {}

        def selected_items():
            return [it for it in state["scan"]["items"]
                    if it["key"] in state.get("selected", set())]

        def fill():
            tv.delete(*tv.get_children())
            labels = state["scan"].get("engine_labels") or {}
            counts = {}
            for it in state["scan"]["items"]:
                counts[it["engine"]] = counts.get(it["engine"], 0) + 1
            for e in state["scan"]["engines"]:
                tv.insert("", "end", iid=e,
                          values=(labels.get(e, "（未写标签名，显示内部代码）"), e,
                                  counts.get(e, 0)))
            voice_tv.delete(*voice_tv.get_children())
            voice_engines.clear()
            chosen = selected_items()
            for it in chosen:
                iid = str(it.get("key") or "")
                if not iid:
                    continue
                engine = it.get("engine") or ""
                voice_engines[iid] = engine
                voice_tv.insert(
                    "", "end", iid=iid,
                    values=(it.get("name") or "（未命名）", it.get("code") or "",
                            labels.get(engine, "（未写标签名，显示内部代码）")))
            vf.configure(text="主列表已勾选的音色（%d，双击编辑 / 右键改标签）" % len(chosen))

        def rename_engine(code):
            cur = (state["scan"].get("engine_labels") or {}).get(code, "")
            new = ask_tag_name(dlg, code, cur)
            if new is None:
                return
            try:
                update_engine_label(state["scan"]["path"], code, new)
            except Exception as ex:
                messagebox.showerror(APP_TITLE, "改名失败：%s" % ex, parent=dlg)
                return
            state["scan"] = scan_pack(state["scan"]["path"])
            refresh_tree()
            fill()
            append_log("标签 %s 改名为「%s」" % (code, new), "ok")

        def rename(event=None):
            sel = tv.selection()
            if not sel:
                messagebox.showinfo(APP_TITLE, "先选一行。", parent=dlg)
                return
            rename_engine(sel[0])

        def rename_from_voice(event=None):
            sel = voice_tv.selection()
            if not sel:
                return
            code = voice_engines.get(sel[0]) or ""
            if code:
                rename_engine(code)

        def edit_voice(event=None):
            """双击音色列表打开编辑；保存/取消后刷新标签管理里的音色清单。"""
            sel = voice_tv.selection()
            if not sel:
                return
            key = sel[0]
            item = next((x for x in state["scan"]["items"] if x["key"] == key), None)
            if not item:
                return

            def after_edit():
                if dlg.winfo_exists():
                    fill()

            do_edit(key, on_close=after_edit)

        def voice_menu(event):
            row = voice_tv.identify_row(event.y)
            if not row:
                return
            voice_tv.selection_set(row)
            menu = tk.Menu(voice_tv, tearoff=0)
            menu.add_command(label="编辑音色…", command=edit_voice)
            menu.add_command(label="改所属标签…", command=rename_from_voice)
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                try:
                    menu.grab_release()
                except Exception:
                    pass

        tv.bind("<Double-1>", rename)
        voice_tv.bind("<Double-1>", edit_voice)
        voice_tv.bind("<Button-3>", voice_menu)
        fill()
        bar = ttk.Frame(dlg, padding=(12, 4, 12, 10))
        bar.pack(fill="x")
        ttk.Button(bar, text="改标签名…", command=rename).pack(side="left")
        ttk.Button(bar, text="编辑选中音色…", command=edit_voice).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="关闭", command=lambda: safe_close_dialog(dlg)).pack(side="right")

    def do_autodesc():
        scan = state["scan"]
        if not scan or scan["mode"] != "config":
            messagebox.showinfo(APP_TITLE, "自动补描述用在有 config.yaml 的语音包上。")
            return
        props = suggest_descriptions(scan)
        if not props:
            messagebox.showinfo(
                APP_TITLE,
                "没有可补的：描述要么已经有了，要么音色名里没有可判断的特征词\n"
                "（比如「祁柔」「心怡」这种人名，工具不会硬编一个）。")
            return
        sample = "\n".join("  %s %s → %s" % (p["code"], p["name"] or "（无名）", p["guess"])
                           for p in props[:8])
        more = "\n  … 还有 %d 个" % (len(props) - 8) if len(props) > 8 else ""
        if not messagebox.askyesno(
                APP_TITLE,
                "按音色名称推断，给 %d 个空描述补上：\n\n%s%s\n\n"
                "只填空白描述，已有描述不动；写入前备份 .bak。继续？"
                % (len(props), sample, more)):
            return
        path = scan["path"]
        try:
            done = autofill_descriptions(path, only={p["key"] for p in props})
        except Exception as ex:
            messagebox.showerror(APP_TITLE, "写入失败：%s" % ex)
            return
        append_log("自动补描述：%d 个音色（按名称推断）" % len(done), "ok")
        load_pack(path)

    def do_name_library(only_key=None, force_all=False):
        """按名称库把音色的名称改成中文名，并把音色/描述写进备注。

        名称库按「平台 + 代号/拼音」唯一命中才处理；已有自定义备注、
        名称库没收录、或有歧义的都不猜。
        """
        scan = state["scan"]
        if not scan:
            messagebox.showinfo(APP_TITLE, "请先载入语音包。")
            return
        if scan["mode"] not in ("config", "folder"):
            messagebox.showinfo(APP_TITLE, "这个包里没有识别到音色列表。")
            return
        if only_key:
            keys = {only_key}
        elif force_all:
            keys = None
        elif state.get("selected"):
            keys = set(state["selected"])
        else:
            keys = None
        props = []
        for it in scan["items"]:
            if keys is not None and it["key"] not in keys:
                continue
            if state.get("aliases", {}).get(it["key"]):
                continue
            entry = library_entry_for(it)
            if not entry:
                continue
            old_name = it.get("name") or ""
            new_name = entry["name"]
            if old_name and not is_placeholder(old_name) and _has_cjk(old_name):
                # 已是中文名时默认不覆盖自定义名称；但如果只是名称库中文名后面
                # 多带了「女 | 青年 | 温柔」这类标签，则清成名称库里的干净名称。
                if name_without_meta(old_name) == entry["name"]:
                    new_name = entry["name"]
                else:
                    new_name = old_name
            new_desc = clean_description(entry.get("desc") or entry.get("voice") or "")
            name_changed = bool(new_name and new_name != old_name)
            desc_changed = bool(
                new_desc and (new_desc != (it.get("desc") or "")
                              or it.get("desc_was_prefixed")))
            if scan["mode"] == "folder":
                # 目录包只能写 .names.json，描述没有地方落盘
                if not name_changed:
                    continue
                desc_changed = False
            if not name_changed and not desc_changed:
                continue
            props.append({"it": it, "name": new_name, "desc": new_desc,
                          "name_changed": name_changed,
                          "desc_changed": desc_changed})
        if not props:
            messagebox.showinfo(
                APP_TITLE,
                "没有可处理的音色。\n\n"
                "名称库要按“平台 + 代号/拼音”唯一命中才会处理；"
                "已有自定义备注、名称库没收录、或有歧义（同一拼音对应多个中文名）的都会跳过。\n\n"
                "如果只想补描述，请确认名称库里这个音色后面确实写了第 5 段“音色”或第 6 段“描述”。")
            return
        name_count = sum(1 for p in props if p["name_changed"])
        desc_count = sum(1 for p in props if p["desc_changed"])
        lines = []
        for p in props[:10]:
            it = p["it"]
            if p["name_changed"]:
                name_part = "%s → %s" % (it["name"] or "（未配置）", p["name"])
            else:
                name_part = "%s（名称不变）" % (it["name"] or "（未配置）")
            desc_part = ("，描述 → %s" % p["desc"]) if p["desc_changed"] else ""
            lines.append("  %s  %s%s" % (it["code"], name_part, desc_part))
        sample = "\n".join(lines)
        more = "\n  … 还有 %d 个" % (len(props) - 10) if len(props) > 10 else ""
        scope = ("当前选中的" if only_key else
                 ("全部" if force_all else
                  ("勾选的" if state.get("selected") else "全部")))
        target = ("写入 config.yaml：名称改成中文名，同时把描述改成名称库里的音色/描述；代号不动。原包先备份 .bak。"
                  if scan["mode"] == "config" else
                  "目录包没有 config.yaml，只能把中文名写进旁边的 .names.json；描述无法写入。")
        if not messagebox.askyesno(
                APP_TITLE,
                "按名称库处理%s %d 个音色：\n\n%s%s\n\n"
                "其中改名 %d 个、改描述 %d 个（同一音色可能两项都改）。\n\n%s\n继续？"
                % (scope, len(props), sample, more, name_count, desc_count, target)):
            return
        path = scan["path"]
        mode = scan["mode"]
        updates = []
        if mode == "config":
            updates = [(p["it"]["engine"], p["it"]["code"],
                        p["name"] if p["name_changed"] else "",
                        not p["it"]["has_speaker"],
                        p["desc"] if p["desc_changed"] else "")
                       for p in props]
        aliases = dict(state.get("aliases", {})) if mode == "folder" else {}
        if mode == "folder":
            for p in props:
                aliases[p["it"]["key"]] = p["name"]

        def job():
            if mode == "config":
                backup_file(path)
                changed, added = apply_speaker_names(path, updates)
                log("名称库：改名 %d 个、改描述 %d 个（写入 %d 处，新增配置 %d 条）"
                    % (name_count, desc_count, changed, added), "ok")
            else:
                save_names(path, aliases)
                log("名称库：改名 %d 个（写入 .names.json）" % name_count, "ok")
            reload_after_change(path)

        # 备份、重写 276MB+ 的 zip、重新扫描都可能很慢；放到后台线程，
        # 主线程只显示“处理中”，否则窗口会像卡死一样。
        run_async(job, "正在写入名称/描述，请稍候…")

    def do_samples():
        scan = state["scan"]
        if not scan or scan["mode"] != "config":
            messagebox.showinfo(APP_TITLE, "按试听补描述用在有 config.yaml 的语音包上。")
            return
        folder = filedialog.askdirectory(
            title="选试听样本文件夹（文件名=代号或名称，wav 最稳）")
        if not folder:
            return
        busy = tk.Toplevel(root)
        busy.title("分析中")
        ttk.Label(busy, text="正在量音高和语速，稍等…", padding=18).pack()
        busy.transient(root)
        busy.grab_set()
        root.update()
        try:
            rows = suggest_sample_descriptions(scan, folder)
        except Exception as ex:
            safe_close_dialog(busy)
            messagebox.showerror(APP_TITLE, "分析失败：%s" % ex)
            return
        safe_close_dialog(busy)
        if not rows:
            messagebox.showinfo(
                APP_TITLE,
                "没有匹配到样本。\n文件名要用代号（如 BV001.wav）或名称（如 祁柔.wav），"
                "放在同一个文件夹里。")
            return
        dlg = tk.Toplevel(root)
        dlg.title("按试听补描述 - 试听测量结果")
        dlg.transient(root)
        fit_dialog(dlg, 720, 420, root)
        tv2 = ttk.Treeview(dlg, columns=("code", "name", "f0", "rate", "guess", "note"),
                           show="headings")
        for col, txt, w in (("code", "代号", 120), ("name", "名称", 110),
                            ("f0", "音高Hz", 80), ("rate", "语速音/秒", 90),
                            ("guess", "建议描述", 110), ("note", "说明", 200)):
            tv2.heading(col, text=txt)
            tv2.column(col, width=w, anchor="w")
        for it, m, guess, note in rows:
            tv2.insert("", "end", iid=it["key"], values=(
                it["code"], it.get("name") or "",
                "%.0f" % m["f0"] if m else "-",
                "%.1f" % m["rate"] if m else "-",
                guess or "-", note))
        tv2.pack(fill="both", expand=True, padx=10, pady=(10, 4))
        usable = [r for r in rows if r[2]]
        hint = ttk.Label(dlg, foreground="#555",
                         text="共 %d 个有样本，其中 %d 个能量出音高；只填空白描述，已有描述不动。"
                              % (len(rows), len(usable)))
        hint.pack(anchor="w", padx=12)

        def apply_now():
            mapping = {it["key"]: guess for it, m, guess, note in usable}
            try:
                done = apply_descriptions(scan["path"], mapping)
            except Exception as ex:
                messagebox.showerror(APP_TITLE, "写入失败：%s" % ex, parent=dlg)
                return
            append_log("按试听补描述：%d 个音色" % len(done), "ok")
            safe_close_dialog(dlg)
            load_pack(scan["path"])

        bar = ttk.Frame(dlg, padding=(12, 6, 12, 10))
        bar.pack(fill="x")
        ttk.Button(bar, text="写入这些建议", command=apply_now).pack(side="left")
        ttk.Button(bar, text="关闭", command=lambda: safe_close_dialog(dlg)).pack(side="right")

    def do_check():
        scan = state["scan"]
        if not scan:
            messagebox.showinfo(APP_TITLE, "先打开一个语音包。")
            return
        path = scan["path"]
        if not zipfile.is_zipfile(path):
            messagebox.showinfo(APP_TITLE, "体检只针对 zip 包；当前是解压后的目录。")
            return

        dlg = tk.Toplevel(root)
        dlg.title("体检报告 · %s" % os.path.basename(path))
        dlg.transient(root)
        fit_dialog(dlg, 980, 720, root)
        head = ttk.Frame(dlg, padding=(12, 10, 12, 4))
        head.pack(fill="x")
        title_var = tk.StringVar(value="正在体检，稍等…")
        ttk.Label(head, textvariable=title_var, font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w")
        body = ttk.Frame(dlg, padding=(12, 4, 12, 4))
        body.pack(fill="both", expand=True)
        txt = tk.Text(body, wrap="word", font=("Microsoft YaHei UI", 9), relief="flat",
                      padx=6, pady=6, background="#fbfbfb")
        bar = ttk.Scrollbar(body, command=txt.yview)
        txt.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)
        txt.tag_configure("error", foreground="#b00020")
        txt.tag_configure("warn", foreground="#b26a00")
        txt.tag_configure("info", foreground="#555")
        txt.tag_configure("ok", foreground="#0a7a3d")
        txt.tag_configure("title", font=("Microsoft YaHei UI", 9, "bold"))
        btns = ttk.Frame(dlg, padding=(12, 4, 12, 10))
        btns.pack(fill="x")
        fix_btn = ttk.Button(btns, text="一键修复（另存新包）", state="disabled", width=20)
        fix_btn.pack(side="right")
        ttk.Button(btns, text="关闭", command=lambda: safe_close_dialog(dlg)).pack(side="right", padx=6)
        ttk.Button(btns, text="重新体检", command=lambda: run()).pack(side="right", padx=6)
        result = {}

        def run_task(job, done):
            box = {}

            def worker():
                try:
                    box["r"] = job()
                except Exception as e:
                    box["e"] = e

            th = threading.Thread(target=worker, daemon=True)
            th.start()

            def poll():
                try:
                    if not dlg.winfo_exists():
                        return
                except Exception:
                    return
                if th.is_alive():
                    dlg.after(150, poll)
                    return
                if "e" in box:
                    messagebox.showerror(APP_TITLE, "体检失败：%s" % box["e"])
                    title_var.set("体检失败")
                    return
                done(box["r"])

            poll()

        def render(d):
            txt.delete("1.0", "end")
            result["diag"] = d
            if not d["items"]:
                txt.insert("end", "没有发现问题，这个包的结构、编码都是正常的。\n", "ok")
            icon = {"error": "✖", "warn": "!", "info": "·"}
            for it in d["items"]:
                txt.insert("end", "%s %s" % (icon[it["level"]], it["title"]), it["level"])
                if it["fixable"]:
                    txt.insert("end", "  （可自动修复）", "info")
                txt.insert("end", "\n    %s\n" % it["detail"], "info")
            txt.insert("end", "\n小结：%d 个致命问题 · %d 个警告 · %d 项可自动修复\n" % (
                d["errors"], d["warns"], d["fixable"]), "title")
            if d["errors"] == 0 and d["warns"] == 0:
                txt.insert("end", "结论：包本身没问题，导不进更可能是 App 端原因——"
                                   "存储权限没给、同名包冲突、或这个 App 版本不认包里的标签页。\n", "info")
            elif d["errors"]:
                txt.insert("end", "结论：标 ✖ 的基本就是导不进去的原因；能自动修的可以点右下角"
                                   "「一键修复」，会另存一个新包，不动原包。\n", "info")
            else:
                txt.insert("end", "结论：没有致命问题，标 ! 的会导致某些音色没头像/没声音/列表重复。\n", "info")
            title_var.set("体检结果：%d 个致命问题 · %d 个警告 · %d 项可自动修复" % (
                d["errors"], d["warns"], d["fixable"]))
            fix_btn.configure(state=("normal" if d["fixable"] else "disabled"))

        def run():
            title_var.set("正在体检，稍等…")
            txt.delete("1.0", "end")
            txt.insert("end", "正在读包 %s …\n" % os.path.basename(path))

            def done(d):
                render(d)
                log("体检 %s：%d 个致命 / %d 个警告" % (
                    os.path.basename(path), d["errors"], d["warns"]),
                    "err" if d["errors"] else "info")

            run_task(lambda: diagnose_pack(path), done)

        def do_fix():
            fix_btn.configure(state="disabled")
            title_var.set("正在修复，另存为新包…")
            txt.insert("end", "\n开始修复…（大包要十几秒）\n", "info")
            outdir = state.get("outdir") or os.path.dirname(path)
            base = os.path.splitext(os.path.basename(path))[0]
            dst = _unique_output(os.path.join(outdir, base + "_修复.zip"))

            def done(r):
                txt.delete("1.0", "end")
                txt.insert("end", "修复完成，新包已另存：\n%s\n\n" % r["dst"], "ok")
                txt.insert("end", "做了这些：\n", "title")
                for a in r["applied"]:
                    txt.insert("end", "  ✓ %s\n" % a)
                rem = r["remaining"]
                txt.insert("end", "\n复查新包：%d 个致命 · %d 个警告\n" % (rem["errors"], rem["warns"]),
                           "title")
                for it in rem["items"]:
                    if it["level"] in ("error", "warn"):
                        txt.insert("end", "  %s %s：%s\n" % (
                            "✖" if it["level"] == "error" else "!", it["title"], it["detail"]),
                            it["level"])
                if not [i for i in rem["items"] if i["level"] in ("error", "warn")]:
                    txt.insert("end", "  自动能修的都修好了，可以拿去 App 里导入试试。\n", "ok")
                title_var.set("修复完成 · 新包 %s" % os.path.basename(r["dst"]))
                log("修复完成：%s" % r["dst"])
                if messagebox.askyesno(APP_TITLE, "修复后的包：\n%s\n\n现在载入它看看吗？" % r["dst"]):
                    load_pack(r["dst"])
                    safe_close_dialog(dlg)

            run_task(lambda: repair_pack(path, dst), done)

        fix_btn.configure(command=do_fix)
        run()

    def reload_after_change(path):
        state["scan"] = scan_pack(path)
        state["aliases"] = load_names(path)
        post(refresh_tree)

    def selected_items():
        return [it for it in (state["scan"] or {}).get("items", [])
                if it["key"] in state["selected"]]

    def do_batch_fields():
        scan = state["scan"]
        if not scan or scan["mode"] != "config":
            messagebox.showinfo(APP_TITLE, "批量改音色信息用在有 config.yaml 的语音包上。")
            return
        items = selected_items()
        if not items:
            messagebox.showinfo(APP_TITLE, "先勾选要改的音色（列表最左边的「选」列）。")
            return
        dlg = tk.Toplevel(root)
        dlg.title("批量改音色信息 · 已勾选 %d 个音色" % len(items))
        dlg.transient(root)
        dlg.grab_set()
        dlg.resizable(False, False)
        f = ttk.Frame(dlg, padding=16)
        f.pack(fill="both", expand=True)
        f.columnconfigure(1, weight=1)
        f.columnconfigure(3, weight=1)
        hint = {"foreground": "#888", "font": ("Microsoft YaHei UI", 9)}
        ttk.Label(f, text="留空 / 选「不改」的字段保持原样；只写勾选的音色。名称和描述可前加、后加或替换。",
                  **hint).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 6))

        name_mode = tk.StringVar(value="不改")
        name_text = tk.StringVar()
        desc_mode = tk.StringVar(value="不改")
        desc_text = tk.StringVar()
        gender_v = tk.StringVar(value="不改")
        type_v = tk.StringVar(value="不改")
        locale_v = tk.StringVar(value="不改")
        speed_v = tk.StringVar(value="不改")
        volume_v = tk.StringVar()
        pitch_v = tk.StringVar(value="不改")
        rate_v = tk.StringVar(value="不改")

        ttk.Label(f, text="音色名").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=name_mode, width=9, state="readonly",
                     values=("不改", "前面加", "后面加", "替换为")).grid(
            row=1, column=1, sticky="w", padx=(0, 8))
        ttk.Entry(f, textvariable=name_text, width=30).grid(
            row=1, column=2, columnspan=2, sticky="we")

        ttk.Label(f, text="描述").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=desc_mode, width=9, state="readonly",
                     values=("不改", "前面加", "后面加", "替换为")).grid(
            row=2, column=1, sticky="w", padx=(0, 8))
        ttk.Entry(f, textvariable=desc_text, width=30).grid(
            row=2, column=2, columnspan=2, sticky="we")

        ttk.Label(f, text="性别").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=gender_v, width=9, state="readonly",
                     values=("不改", "女性", "男性")).grid(row=3, column=1, sticky="w", padx=(0, 8))
        ttk.Label(f, text="类型").grid(row=3, column=2, sticky="w", padx=(8, 4))
        ttk.Combobox(f, textvariable=type_v, width=9, state="readonly",
                     values=("不改", "离线", "在线", "其它")).grid(row=3, column=3, sticky="w")

        ttk.Label(f, text="语言").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=locale_v, width=9,
                     values=("不改",) + LOCALE_OPTS).grid(row=4, column=1, sticky="w", padx=(0, 8))
        ttk.Label(f, text="采样率").grid(row=4, column=2, sticky="w", padx=(8, 4))
        ttk.Combobox(f, textvariable=rate_v, width=9, state="readonly",
                     values=("不改",) + RATE_OPTS).grid(row=4, column=3, sticky="w")

        ttk.Label(f, text="语速").grid(row=5, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=speed_v, width=12, state="normal",
                     values=("不改",) + SPEED_PRESETS).grid(
            row=5, column=1, sticky="w", padx=(0, 8))
        ttk.Label(f, text="音量").grid(row=5, column=2, sticky="w", padx=(8, 4))
        ttk.Entry(f, textvariable=volume_v, width=12).grid(row=5, column=3, sticky="w")
        ttk.Label(f, text="音调").grid(row=6, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=pitch_v, width=12, state="normal",
                     values=("不改",) + PITCH_PRESETS).grid(
            row=6, column=1, sticky="w", padx=(0, 8))
        ttk.Label(f, text="例：语速 1.0 / 音量 2.0 / 音调 1.0；名称前加「【豆包AI】」可快速分组",
                  **hint).grid(row=6, column=2, columnspan=2, sticky="w")

        def confirm():
            def num(v, label):
                v = v.strip()
                if not v or v == "不改":
                    return None
                if not re.fullmatch(r"\d+(\.\d+)?", v):
                    raise ValueError("%s 只能填数字，比如 1.0" % label)
                return v

            changes = {}
            try:
                if gender_v.get() != "不改":
                    changes["gender"] = _opt_key(gender_v.get(), GENDER_MAP)
                if type_v.get() != "不改":
                    changes["type"] = _opt_key(type_v.get(), TYPE_MAP)
                if locale_v.get().strip() and locale_v.get().strip() != "不改":
                    changes["locale"] = locale_v.get().strip()
                if rate_v.get() != "不改":
                    changes["sampleRate"] = _rate_key(rate_v.get())
                for key, var, label in (("speed", speed_v, "语速"), ("volume", volume_v, "音量"),
                                        ("pitch", pitch_v, "音调")):
                    v = num(var.get(), label)
                    if v:
                        changes[key] = v
            except ValueError as ex:
                messagebox.showwarning(APP_TITLE, str(ex), parent=dlg)
                return
            text = desc_text.get().strip()
            if desc_mode.get() != "不改" and desc_mode.get() != "替换为" and not text:
                messagebox.showwarning(APP_TITLE, "描述要填要加的文字。", parent=dlg)
                return
            name_text_v = name_text.get().strip()
            if name_mode.get() != "不改" and not name_text_v:
                messagebox.showwarning(APP_TITLE, "音色名要填要加的文字。", parent=dlg)
                return
            if name_mode.get() == "不改" and name_text_v:
                messagebox.showwarning(
                    APP_TITLE, "音色名填了文字，但右边模式还是「不改」。\n\n"
                               "请选「前面加 / 后面加 / 替换为」，否则这段文字不会写入。",
                    parent=dlg)
                return
            if desc_mode.get() == "不改" and text:
                messagebox.showwarning(
                    APP_TITLE, "描述填了文字，但右边模式还是「不改」。\n\n"
                               "请选「前面加 / 后面加 / 替换为」，否则这段文字不会写入。",
                    parent=dlg)
                return
            field_keys = list(changes)
            if desc_mode.get() != "不改":
                field_keys.append("desc")
            if name_mode.get() != "不改":
                field_keys.append("name")
            if not field_keys:
                messagebox.showinfo(APP_TITLE, "没有要改的字段。", parent=dlg)
                return

            edits = []
            for it in items:
                if not it.get("has_speaker"):
                    continue
                ch = dict(changes)
                if desc_mode.get() != "不改":
                    ch["desc"] = apply_text_mode(it.get("desc") or "", desc_mode.get(), text)
                if name_mode.get() != "不改":
                    ch["name"] = apply_text_mode(it.get("name") or "", name_mode.get(), name_text_v)
                if ch:
                    edits.append((it["engine"], it["code"], ch))
            if not edits:
                messagebox.showinfo(APP_TITLE, "勾选的音色都没有配置条目，改不了字段。", parent=dlg)
                return
            if not messagebox.askyesno(
                    APP_TITLE, "将修改 %d 个音色的 %d 个字段：\n%s\n\n写入前会备份 .bak，继续？" % (
                        len(edits), len(set(field_keys)),
                        "、".join(sorted(set(field_keys)))),
                    parent=dlg):
                return
            safe_close_dialog(dlg)
            path = scan["path"]

            def job():
                backup_file(path)
                r = batch_update_speakers(path, edits)
                log("批量改音色信息：%d 个音色、%d 处" % (len(r["items"]), r["fields"]))
                reload_after_change(path)

            run_async(job)

        bar = ttk.Frame(f)
        bar.grid(row=7, column=0, columnspan=4, sticky="e", pady=(16, 0))
        ttk.Button(bar, text="确认修改", command=confirm).pack(side="right", padx=(8, 0))
        ttk.Button(bar, text="取消", command=lambda: safe_close_dialog(dlg)).pack(side="right")
        dlg.update_idletasks()
        fit_dialog(dlg, dlg.winfo_reqwidth(), dlg.winfo_reqheight(), root)

    def do_merge_packs():
        if state["running"]:
            messagebox.showinfo(APP_TITLE, "正在处理中，请稍候…")
            return
        log("多选合并成一个包：按住 Ctrl 多选 2 个以上 zip → 看预览 → 选保存位置。")
        test_paths = os.environ.get("MULTITTS_MERGE_TEST_PATHS") or ""
        if test_paths:
            paths = [p for p in test_paths.split(";") if p]
        else:
            paths = filedialog.askopenfilenames(
                title="多选合并成一个包 · 第 1 步：按住 Ctrl 选中 2 个以上 zip，再点「打开」",
                initialdir=merge_start_dir(state),
                filetypes=[("MultiTTS 语音包", "*.zip"), ("所有文件", "*.*")])
        paths = list(paths or ())
        if not paths:
            return
        if len(paths) < 2:
            messagebox.showinfo(APP_TITLE, "至少选择 2 个语音包才能合并。")
            return
        try:
            merge_dir = os.path.dirname(os.path.abspath(paths[0]))
            if os.path.isdir(merge_dir):
                state["merge_dir"] = merge_dir
                persist_settings()
        except Exception:
            pass

        state["running"] = True
        set_busy(True, "正在扫描 %d 个包…" % len(paths))

        def run_job(job, done):
            def worker():
                try:
                    result, err = job(), None
                except Exception as ex:
                    result, err = None, ex

                def finish():
                    state["running"] = False
                    set_busy(False)
                    if err is not None:
                        messagebox.showerror(APP_TITLE, "合并失败：%s" % err)
                        return
                    done(result)
                post(finish)

            threading.Thread(target=worker, daemon=True).start()

        def show_preview(plan):
            dlg = tk.Toplevel(root)
            dlg.title("第 2 步 · 合并预览 · %d 个包 / %d 个音色" % (
                len(plan["packs"]), len(plan["items"])))
            dlg.geometry("1120x600")
            dlg.minsize(900, 500)
            dlg.transient(root)
            dlg.grab_set()

            info = ttk.Frame(dlg, padding=(12, 10))
            info.pack(fill="x")
            ttk.Label(info, text="第 2 步（共 3 步）：已选 %d 个包，检查下面的预览；确认包数、音色数、标签名无误，再进入第 3 步。" % len(plan["packs"]),
                      font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w")
            ttk.Label(info, text="合并规则：按内部代码合并；同代码同代号自动加 _2/_3；头像随代号重命名。",
                      foreground="#555").pack(anchor="w", pady=(4, 0))
            labels = "、".join("%s=%s" % (k, v) for k, v in plan["engine_labels"].items())
            ttk.Label(info, text="标签名：%s" % (labels or "（无）"),
                      wraplength=930, justify="left").pack(anchor="w", pady=(3, 0))

            cols = ("pack", "engines", "items", "renames", "note")
            tree = ttk.Treeview(dlg, columns=cols, show="headings", height=min(10, max(3, len(plan["packs"]))))
            for col, title, width, anchor in (
                    ("pack", "包", 330, "w"), ("engines", "内部代码", 180, "w"),
                    ("items", "音色", 70, "center"), ("renames", "重名改名", 90, "center"),
                    ("note", "备注", 250, "w")):
                tree.heading(col, text=title)
                tree.column(col, width=width, anchor=anchor, stretch=(col in ("pack", "note")))
            for i, pack in enumerate(plan["packs"]):
                pack_items = [it for it in plan["items"] if it.get("pack_index") == i]
                engs = sorted({it["engine"] for it in pack_items})
                renames = sum(1 for r in plan["code_renames"] if r.get("pack") == pack["name"])
                note = "跳过纯模型文件" if any(pack["name"] in w and "跳过" in w for w in plan["warnings"]) else ""
                tree.insert("", "end", values=(pack["name"], "、".join(engs) or "—",
                                               len(pack_items), renames, note))
            tree.pack(fill="both", expand=True, padx=12)

            msg = []
            if plan["code_renames"]:
                sample = "、".join("%s→%s" % (r["old"], r["new"]) for r in plan["code_renames"][:4])
                msg.append("重名代号 %d 个，已自动改名（例：%s）" % (len(plan["code_renames"]), sample))
            if plan["label_conflicts"]:
                for c in plan["label_conflicts"]:
                    msg.append("同一内部代码「%s」有多个标签：%s；合并后保留「%s」"
                               % (c["engine"], " / ".join(c["labels"]), c["keep"]))
            if plan["warnings"]:
                msg.extend(plan["warnings"])
            if plan["errors"]:
                msg.insert(0, "发现以下错误，修复前不能合并：")
                msg.extend(plan["errors"])
            detail = tk.Text(dlg, height=5, wrap="word", font=font_ui)
            detail.pack(fill="x", padx=12, pady=(8, 4))
            detail.insert("1.0", "\n".join(msg) if msg else "没有发现代号/标签冲突。")
            detail.config(state="disabled")

            bar = ttk.Frame(dlg, padding=(12, 6, 12, 12))
            bar.pack(fill="x", side="bottom")
            bar.columnconfigure(0, weight=1)
            ttk.Label(bar, text="第 3 步（共 3 步）：点右边按钮，选择新包的保存位置。",
                      foreground="#555").grid(row=0, column=0, sticky="w")
            go = ttk.Button(bar, text="输出并合并…")
            go.grid(row=0, column=2, padx=(8, 24))
            cancel = ttk.Button(bar, text="取消",
                                command=lambda: (dlg.grab_release(), safe_close_dialog(dlg)))
            cancel.grid(row=0, column=1, padx=(12, 0))
            if plan["errors"]:
                go.config(state="disabled")

            def finish_merge(result):
                log("合并完成：%s（%d 个音色 / %d 个标签）"
                    % (os.path.basename(result["output"]), result["items"], len(result["engines"])))
                extra = []
                if result["code_renames"]:
                    extra.append("重名代号改名 %d 个" % len(result["code_renames"]))
                if result["label_conflicts"]:
                    extra.append("同标签冲突 %d 处（已按预览保留）" % len(result["label_conflicts"]))
                if not os.environ.get("MULTITTS_TEST_NOMSG"):
                    messagebox.showinfo(
                        APP_TITLE,
                        "合并完成：\n%s\n\n%d 个音色 / %d 个标签\n原包没有改动。\n%s"
                        % (result["output"], result["items"], len(result["engines"]),
                           ("\n" + "；".join(extra)) if extra else ""))
                try:
                    dlg.grab_release()
                    safe_close_dialog(dlg)
                except Exception:
                    pass
                try:
                    load_pack(result["output"])
                except Exception as ex:
                    messagebox.showwarning(APP_TITLE, "合并包已生成，但自动载入失败：%s" % ex)

            def start_merge():
                outdir = merge_start_dir(state) or os.path.dirname(plan["paths"][0])
                initial = "合并语音包_%s.zip" % time.strftime("%Y%m%d_%H%M")
                dst = os.environ.get("MULTITTS_MERGE_OUT") or ""
                if not dst:
                    dst = filedialog.asksaveasfilename(
                        parent=dlg, title="第 3 步：给合并后的新包起名并保存",
                        initialdir=outdir, initialfile=initial,
                        defaultextension=".zip",
                        filetypes=[("MultiTTS 语音包", "*.zip")])
                if not dst:
                    return
                if not dst.lower().endswith(".zip"):
                    dst += ".zip"
                try:
                    if os.path.normcase(os.path.abspath(dst)) in {
                            os.path.normcase(os.path.abspath(p)) for p in plan["paths"]}:
                        messagebox.showerror(APP_TITLE, "输出文件不能覆盖源包，请换一个文件名。")
                        return
                except Exception:
                    pass
                go.config(state="disabled")
                state["running"] = True
                set_busy(True, "正在合并 %d 个音色…" % len(plan["items"]))
                run_job(lambda: merge_packs(plan, dst), finish_merge)

            go.config(command=start_merge)

        run_job(lambda: build_merge_plan(paths), show_preview)

    def do_gallery():
        scan = state["scan"]
        if not scan or scan["mode"] != "config":
            messagebox.showinfo(APP_TITLE, "素材库配头像用在有 config.yaml 的语音包上。")
            return
        root_dir = state.get("avatar_root") or DEFAULT_AVATAR_ROOT
        try:
            pool = build_avatar_pool(root_dir)
        except Exception as ex:
            messagebox.showerror(APP_TITLE, "素材库读取失败：%s" % ex)
            return
        all_items = pool.get("items") or []
        if not all_items:
            messagebox.showinfo(APP_TITLE, "素材库里没找到头像。\n目录：%s" % root_dir)
            return
        dlg = tk.Toplevel(root)
        dlg.title("素材库头像 · %d 张（%s）" % (len(all_items), os.path.basename(root_dir)))
        dlg.transient(root)
        fit_dialog(dlg, 980, 700, root)
        top = ttk.Frame(dlg, padding=(12, 10, 12, 4))
        top.pack(fill="x")
        g_v = tk.StringVar(value="全部")
        a_v = tk.StringVar(value="全部")
        p_v = tk.StringVar(value="全部")
        ttk.Label(top, text="性别").pack(side="left")
        ttk.Combobox(top, textvariable=g_v, width=6, state="readonly",
                     values=("全部", "女", "男", "未知")).pack(side="left", padx=(4, 10))
        ttk.Label(top, text="年龄感").pack(side="left")
        ttk.Combobox(top, textvariable=a_v, width=10, state="readonly",
                     values=("全部", "0 童声", "1 少年少女", "2 青年", "3 成熟", "4 中老年",
                             "未知")).pack(side="left", padx=(4, 10))
        packs = sorted({c["pack"] for c in all_items})
        ttk.Label(top, text="来源包").pack(side="left")
        ttk.Combobox(top, textvariable=p_v, width=28, state="readonly",
                     values=("全部",) + tuple(packs)).pack(side="left", padx=(4, 10))
        stat = ttk.Label(top, text="", foreground="#555")
        stat.pack(side="left", padx=(6, 0))

        wrap = ttk.Frame(dlg, padding=(12, 0, 12, 4))
        wrap.pack(fill="both", expand=True)
        canvas = tk.Canvas(wrap, highlightthickness=0)
        vsb2 = ttk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb2.set)
        vsb2.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        inner = ttk.Frame(canvas)
        canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))
        inner.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

        state_g = {"offset": 0, "items": [], "sel": None, "refs": {}, "page": 48}
        bar = ttk.Frame(dlg, padding=(12, 4, 12, 10))
        bar.pack(fill="x")
        sel_lbl = ttk.Label(bar, text="先点一张头像", foreground="#555")
        sel_lbl.pack(side="left")

        def current_pool():
            out = all_items
            if g_v.get() != "全部":
                want = {"女": "0", "男": "1", "未知": ""}[g_v.get()]
                out = [c for c in out if (c.get("gender") or "") == want]
            if a_v.get() != "全部":
                if a_v.get() == "未知":
                    out = [c for c in out if c.get("age") is None]
                else:
                    rank = int(a_v.get().split()[0])
                    out = [c for c in out if c.get("age") == rank]
            if p_v.get() != "全部":
                out = [c for c in out if c["pack"] == p_v.get()]
            return out

        def load_page(reset=True):
            if reset:
                for w in inner.winfo_children():
                    w.destroy()
                state_g["offset"] = 0
                state_g["sel"] = None
                state_g["refs"] = {}
                canvas.yview_moveto(0)
            items = state_g["items"]
            end = min(len(items), state_g["offset"] + state_g["page"])
            for w in inner.winfo_children():
                if getattr(w, "_more", False):
                    w.destroy()
            for idx in range(state_g["offset"], end):
                c = items[idx]
                cell = tk.Frame(inner, bd=2, relief="flat", highlightthickness=0)
                cell.grid(row=idx // 8, column=idx % 8, padx=4, pady=4)
                img = None
                key = "%s|%s" % (c["zip"], c["entry"])
                if key in state_g["refs"]:
                    img = state_g["refs"][key]
                else:
                    try:
                        with zipfile.ZipFile(c["zip"]) as z:
                            raw = z.read(c["entry"])
                        pil = Image.open(io.BytesIO(raw)) if Image is not None else None
                        if pil is not None:
                            pil.load()
                            pil.thumbnail((84, 84))
                            buf = io.BytesIO()
                            pil.convert("RGBA").save(buf, format="PNG")
                            img = tk.PhotoImage(data=base64.b64encode(buf.getvalue()).decode("ascii"))
                        else:
                            img = tk.PhotoImage(data=base64.b64encode(raw).decode("ascii"))
                            f2 = max(1, int(max(img.width(), img.height()) / 84))
                            if f2 > 1:
                                img = img.subsample(f2, f2)
                        state_g["refs"][key] = img
                    except Exception:
                        img = None
                lb = ttk.Label(cell, image=img, text="" if img else "坏图", anchor="center")
                lb.image = img
                lb.pack()
                who = (c.get("owner") or c.get("base") or "").strip()
                ttk.Label(cell, text=who[:16], font=("Microsoft YaHei UI", 8),
                          wraplength=92, justify="center").pack()
                ttk.Label(cell, text=c["pack"][:14], font=("Microsoft YaHei UI", 7),
                          foreground="#888").pack()

                def pick(event, cc=c, cellw=cell):
                    state_g["sel"] = cc
                    for w2 in inner.winfo_children():
                        try:
                            w2.configure(relief="flat", bd=2)
                        except Exception:
                            pass
                    cellw.configure(relief="solid", bd=2)
                    sel_lbl.config(text="已选：%s（%s）" % (
                        cc.get("owner") or cc["base"], cc["pack"]))

                for w2 in (cell, lb):
                    w2.bind("<Button-1>", pick)
            state_g["offset"] = end
            if end < len(items):
                more = ttk.Button(inner, text="加载更多（还有 %d 张）" % (len(items) - end),
                                  command=lambda: load_page(reset=False))
                more._more = True
                more.grid(row=(end // 8) + 1, column=0, columnspan=8, pady=10)
            stat.config(text="筛出 %d 张 · 已显示 %d" % (len(items), end))

        def refresh_pool():
            state_g["items"] = current_pool()
            load_page(True)

        for v in (g_v, a_v, p_v):
            v.trace_add("write", lambda *a: refresh_pool())

        def assign():
            c = state_g["sel"]
            if not c:
                messagebox.showinfo(APP_TITLE, "先在下面点一张头像。", parent=dlg)
                return
            targets = [it for it in selected_items() if it.get("has_speaker")]
            if not targets:
                messagebox.showinfo(APP_TITLE, "先在主界面勾选要配头像的音色。", parent=dlg)
                return
            try:
                with zipfile.ZipFile(c["zip"]) as z:
                    raw = z.read(c["entry"])
                payload, ext = prepare_avatar(raw, c.get("ext") or ".png")
            except Exception as ex:
                messagebox.showerror(APP_TITLE, "读图失败：%s" % ex, parent=dlg)
                return
            if not messagebox.askyesno(
                    APP_TITLE, "把这张头像写给 %d 个勾选的音色？\n来源：%s / %s" % (
                        len(targets), c["pack"], c.get("owner") or c["base"]), parent=dlg):
                return
            safe_close_dialog(dlg)
            path = scan["path"]
            pairs = [(t, payload, ext) for t in targets]

            def job():
                backup_file(path)
                arcs = batch_replace_avatars(path, [
                    {"engine": t["engine"], "code": t["code"],
                     "data": data, "name": t["code"] + ext} for t, data, ext in pairs])
                log("从素材库给 %d 个音色配了头像（%s）" % (len(arcs), c["pack"]))
                reload_after_change(path)

            run_async(job)

        def block_one():
            c = state_g["sel"]
            if not c:
                messagebox.showinfo(APP_TITLE, "先点一张头像。", parent=dlg)
                return
            data = load_avatar_ignore(root_dir)
            data["items"].append("%s|%s" % (c["zip"], c["entry"]))
            save_avatar_ignore(root_dir, data)
            clear_avatar_pool_cache()
            messagebox.showinfo(APP_TITLE, "已拉黑这张，之后自动配图不会再选它。", parent=dlg)
            safe_close_dialog(dlg)
            do_gallery()

        def block_pack():
            c = state_g["sel"]
            if not c:
                messagebox.showinfo(APP_TITLE, "先点一张头像（用来确定是哪个包）。", parent=dlg)
                return
            if not messagebox.askyesno(APP_TITLE, "拉黑整个素材包？\n%s" % c["pack"], parent=dlg):
                return
            data = load_avatar_ignore(root_dir)
            data["packs"].append(c["pack"])
            save_avatar_ignore(root_dir, data)
            clear_avatar_pool_cache()
            safe_close_dialog(dlg)
            do_gallery()

        def clear_ignore():
            if not messagebox.askyesno(APP_TITLE, "清空所有头像黑名单？", parent=dlg):
                return
            save_avatar_ignore(root_dir, {"items": [], "packs": []})
            clear_avatar_pool_cache()
            safe_close_dialog(dlg)
            do_gallery()

        ttk.Button(bar, text="给勾选音色用这张", command=assign).pack(side="right", padx=(6, 0))
        ttk.Button(bar, text="关闭", command=lambda: safe_close_dialog(dlg)).pack(side="right")
        ttk.Button(bar, text="拉黑这张", command=block_one).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="拉黑整个包", command=block_pack).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="清空黑名单", command=clear_ignore).pack(side="left", padx=(6, 0))
        refresh_pool()

    def do_csv():
        scan = state["scan"]
        if not scan:
            messagebox.showinfo(APP_TITLE, "先打开一个语音包。")
            return
        items = visible_items()
        dst = filedialog.asksaveasfilename(
            title="导出清单 CSV", defaultextension=".csv",
            initialfile=os.path.splitext(os.path.basename(scan["path"]))[0] + "_清单.csv",
            filetypes=[("CSV", "*.csv")])
        if not dst:
            return
        try:
            n = export_inventory_csv({"items": items}, dst)
        except Exception as ex:
            messagebox.showerror(APP_TITLE, "导出失败：%s" % ex)
            return
        append_log("已导出清单 %s（%d 条，当前筛选结果）" % (dst, n), "ok")

    def do_fix_dups():
        scan = state["scan"]
        if not scan or scan["mode"] != "config":
            messagebox.showinfo(APP_TITLE, "重复代号修复用在有 config.yaml 的语音包上。")
            return
        dups = find_duplicate_codes(scan)
        if not dups:
            messagebox.showinfo(APP_TITLE, "没有发现重复代号。")
            return
        lines = []
        for g in dups[:8]:
            lines.append("%s：%s × %d" % (g["engine"], g["code"], len(g["items"])))
        more = "\n… 还有 %d 组" % (len(dups) - 8) if len(dups) > 8 else ""
        if not messagebox.askyesno(
                APP_TITLE, "发现 %d 组重复代号：\n\n%s%s\n\n"
                           "每组保留第一个，其余改成 code_2、code_3，模型和头像一起改名。\n"
                           "写入前备份 .bak，继续？" % (len(dups), "\n".join(lines), more)):
            return
        path = scan["path"]

        def job():
            backup_file(path)
            done = fix_duplicate_codes(path, log=lambda m: log(m))
            log("重复代号修好 %d 个" % len(done))
            reload_after_change(path)

        run_async(job)

    def do_clean_missing():
        scan = state["scan"]
        if not scan or scan["mode"] != "config":
            messagebox.showinfo(APP_TITLE, "清理缺模型用在有 config.yaml 的语音包上。")
            return
        bad = missing_model_items(scan)
        if not bad:
            messagebox.showinfo(APP_TITLE, "没有缺模型的音色。")
            return
        sample = "\n".join("  %s / %s %s" % (it["engine"], it["code"], it.get("name") or "")
                           for it in bad[:10])
        more = "\n  … 还有 %d 个" % (len(bad) - 10) if len(bad) > 10 else ""
        if not messagebox.askyesno(
                APP_TITLE, "这 %d 个音色在包内没有任何模型文件，导入后会没声音：\n\n%s%s\n\n"
                           "从新包中删掉它们（另存，不动原包）？" % (len(bad), sample, more)):
            return
        src = scan["path"]
        dst = out_path(src, "_清理缺模型")
        if os.path.exists(dst) and not messagebox.askyesno(APP_TITLE, "输出文件已存在，覆盖？\n%s" % dst):
            return
        drop = [it["key"] for it in bad]

        def job():
            r = build_pack(src, dst, drop_keys=drop)
            log("已清理 %d 个缺模型音色：%s" % (len(drop), r["output"]))
            log("剩余 %d 个音色" % len(r["scan"]["items"]))

        run_async(job)

    def do_backups():
        scan = state["scan"]
        if not scan:
            messagebox.showinfo(APP_TITLE, "先打开一个语音包。")
            return
        path = scan["path"]
        dlg = tk.Toplevel(root)
        dlg.title("备份管理 · %s" % os.path.basename(path))
        dlg.transient(root)
        fit_dialog(dlg, 760, 420, root)
        top = ttk.Frame(dlg, padding=(12, 10, 12, 4))
        top.pack(fill="x")
        ttk.Label(top, text="每次改动前的 .bak 都在这里；恢复会用选中的备份覆盖当前包。",
                  foreground="#555").pack(anchor="w")
        body = ttk.Frame(dlg, padding=(12, 4, 12, 4))
        body.pack(fill="both", expand=True)
        tv = ttk.Treeview(body, columns=("name", "size", "time"), show="headings", height=10)
        for col, txt, w in (("name", "备份文件", 420), ("size", "大小", 110), ("time", "时间", 160)):
            tv.heading(col, text=txt)
            tv.column(col, width=w, anchor="w" if col == "name" else "center")
        sb2 = ttk.Scrollbar(body, command=tv.yview)
        tv.configure(yscrollcommand=sb2.set)
        tv.pack(side="left", fill="both", expand=True)
        sb2.pack(side="right", fill="y")
        rows = {}

        def fill():
            tv.delete(*tv.get_children())
            rows.clear()
            for b in list_backups(path):
                iid = b["path"]
                rows[iid] = b
                tv.insert("", "end", iid=iid, values=(
                    b["name"], human_size(b["size"]),
                    time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(b["mtime"]))))

        def restore():
            sel = tv.selection()
            if not sel:
                messagebox.showinfo(APP_TITLE, "先选一个备份。", parent=dlg)
                return
            b = rows[sel[0]]
            if not messagebox.askyesno(
                    APP_TITLE, "用这个备份覆盖当前包？\n%s\n%s" % (b["name"], b["path"]), parent=dlg):
                return
            try:
                shutil.copy2(b["path"], path)
            except Exception as ex:
                messagebox.showerror(APP_TITLE, "恢复失败：%s" % ex, parent=dlg)
                return
            append_log("已从备份恢复：%s" % b["name"], "ok")
            safe_close_dialog(dlg)
            load_pack(path)

        def delete():
            sel = tv.selection()
            if not sel:
                messagebox.showinfo(APP_TITLE, "先选一个备份。", parent=dlg)
                return
            b = rows[sel[0]]
            if not messagebox.askyesno(APP_TITLE, "删除这个备份？\n%s" % b["name"], parent=dlg):
                return
            try:
                os.remove(b["path"])
            except Exception as ex:
                messagebox.showerror(APP_TITLE, "删除失败：%s" % ex, parent=dlg)
                return
            fill()

        bar = ttk.Frame(dlg, padding=(12, 4, 12, 10))
        bar.pack(fill="x")
        ttk.Button(bar, text="恢复选中", command=restore).pack(side="right", padx=(6, 0))
        ttk.Button(bar, text="关闭", command=lambda: safe_close_dialog(dlg)).pack(side="right")
        ttk.Button(bar, text="删除选中", command=delete).pack(side="left")
        fill()

    sel_lbl = ttk.Label(ops_a, text="已选 0", foreground="#888")
    sel_lbl.pack(side="left", padx=(0, 10))
    state["sel_lbl"] = sel_lbl

    b4 = ttk.Button(ops_a, text="删除勾选音色", command=do_drop)
    b5 = ttk.Button(ops_a, text="导出勾选为一个包", command=do_keep)
    b6 = ttk.Button(ops_a, text="每个音色各一个包", command=do_extract)
    b7 = ttk.Button(ops_b, text="编辑名称/ID…", command=lambda: do_edit())
    b8 = ttk.Button(ops_b, text="更换头像…", command=do_replace_avatar)
    b10 = ttk.Button(ops_b, text="新建音色…", command=lambda: do_edit(is_new=True))
    b9 = ttk.Button(ops_b, text="恢复备份", command=do_restore)
    b11 = ttk.Button(ops_b, text="体检 / 修复…", command=do_check)
    b12 = ttk.Button(ops_b, text="标签管理…", command=do_engines)
    desc_mb = ttk.Menubutton(ops_b, text="描述工具 ▾")
    dmenu = tk.Menu(desc_mb, tearoff=0)
    dmenu.add_command(label="自动补描述…", command=do_autodesc)
    dmenu.add_command(label="按试听补描述…", command=do_samples)
    desc_mb["menu"] = dmenu
    mb = ttk.Menubutton(ops_a, text="批量工具 ▾")
    menu = tk.Menu(mb, tearoff=0)
    menu.add_command(label="多选合并成一个包…（Ctrl 多选）", command=do_merge_packs)
    menu.add_command(label="批量改音色信息…", command=do_batch_fields)
    menu.add_command(label="按名称库批量改中文名和描述…", command=lambda: do_name_library())
    menu.add_command(label="从素材库配头像…", command=do_gallery)
    menu.add_separator()
    menu.add_command(label="导出清单 CSV…", command=do_csv)
    menu.add_command(label="修复重复代号…", command=do_fix_dups)
    menu.add_command(label="清理缺模型音色…", command=do_clean_missing)
    menu.add_separator()
    menu.add_command(label="备份管理…", command=do_backups)
    mb["menu"] = menu
    for b in (b4, b5, b6):
        b.pack(side="left", padx=4)
    for b in (b7, b8, b10, b9, b11, b12):
        b.pack(side="left", padx=4)
    desc_mb.pack(side="right", padx=(6, 0))
    mb.pack(side="right", padx=(6, 0))
    action_buttons = [b1, b2, b3, b4, b5, b6, b7, b8, b10, b9, b11, b12, desc_mb, mb]

    def persist_settings():
        try:
            save_settings({
                "output_dir": state.get("outdir") or "",
                "avatar_root": state.get("avatar_root") or DEFAULT_AVATAR_ROOT,
                "auto_avatar": bool(state.get("auto_avatar")),
                "merge_dir": state.get("merge_dir") or "",
                "keep_selected_on_search": bool(state.get("keep_selected_on_search", True)),
            })
            return True
        except Exception as ex:
            append_log("保存配置失败：%s" % ex, "err")
            return False

    def reset_out():
        state["outdir"] = None
        out_var.set("输出到源包所在目录")
        persist_settings()

    def set_auto_avatar():
        state["auto_avatar"] = bool(auto_var.get())
        persist_settings()

    def open_settings_file():
        p = settings_path()
        try:
            if not os.path.exists(p):
                persist_settings()
            os.startfile(p)
        except Exception as ex:
            messagebox.showerror(APP_TITLE, "打不开配置文件：\n%s\n\n%s" % (p, ex))

    out_row = ttk.Frame(root, padding=(12, 0, 12, 4))
    out_row.pack(fill="x")
    out_row2 = ttk.Frame(root, padding=(12, 0, 12, 6))
    out_row2.pack(fill="x")
    out_var = tk.StringVar(value=shorten_path(state["outdir"]) if state.get("outdir")
                           else "输出到源包所在目录")
    ttk.Button(out_row, text="配置文件…", command=open_settings_file).pack(side="right")
    ttk.Label(out_row, text="输出目录：").pack(side="left")
    out_lbl = ttk.Label(out_row, textvariable=out_var, foreground="#555", cursor="hand2")
    out_lbl.pack(side="left")
    out_lbl.bind("<Button-1>", lambda e: messagebox.showinfo(
        APP_TITLE, "输出目录：\n%s" % (state.get("outdir") or "输出到源包所在目录")))
    ttk.Button(out_row, text="更改…", command=lambda: choose_out()).pack(side="left", padx=6)
    ttk.Button(out_row, text="恢复默认", command=reset_out).pack(side="left")

    auto_var = tk.BooleanVar(value=bool(state.get("auto_avatar")))
    ttk.Checkbutton(
        out_row2, text="导出补头像(性别+年龄感)", variable=auto_var,
        command=set_auto_avatar
    ).pack(side="left")
    av_var = tk.StringVar(value="素材库：%s" % os.path.basename(state.get("avatar_root") or ""))

    def choose_avatar_root():
        d = filedialog.askdirectory(title="选一个装着语音包的素材目录（会扫里面的 zip 找头像）",
                                    initialdir=state.get("avatar_root") or None)
        if d:
            state["avatar_root"] = d
            av_var.set("素材库：%s" % os.path.basename(d))
            persist_settings()
            append_log("头像素材库改为 %s" % d, "ok")

    ttk.Label(out_row2, textvariable=av_var, foreground="#555").pack(side="left", padx=(18, 4))
    ttk.Button(out_row2, text="换目录…", command=choose_avatar_root).pack(side="left")
    busy_lbl = ttk.Label(out_row2, text="", foreground="#0067b8")
    busy_lbl.pack(side="right", padx=(8, 0))
    state["busy_lbl"] = busy_lbl

    def choose_out():
        d = filedialog.askdirectory(title="选择输出目录")
        if d:
            state["outdir"] = d
            out_var.set(shorten_path(d))
            persist_settings()
            append_log("输出目录改为 %s" % d, "ok")

    logf = ttk.LabelFrame(root, text="日志", padding=6)
    logf.pack(fill="both", expand=False, padx=12, pady=(0, 10))
    log_text = tk.Text(logf, height=3, wrap="word", font=("Consolas", 9),
                       bg="#111417", fg="#d7dde3", insertbackground="#fff",
                       relief="flat", padx=8, pady=6)
    sb = ttk.Scrollbar(logf, orient="vertical", command=log_text.yview)
    log_text.configure(yscrollcommand=sb.set)
    log_text.pack(side="left", fill="both", expand=True)
    sb.pack(side="left", fill="y")
    log_text.tag_config("err", foreground="#ff6b6b")
    log_text.tag_config("ok", foreground="#5fd58a")
    log_text.insert("end", "%s %s 已启动。\n" % (APP_TITLE, APP_VERSION))
    append_log("配置文件：%s" % settings_path())
    if settings_err:
        append_log(settings_err, "err")
    if settings_warning:
        append_log(settings_warning, "err")

    # 重排一次：底部控制条先占位，窗口变矮时按钮不会被列表挤出屏幕
    for _w in (logf, out_row2, out_row, ops):
        _w.pack_forget()
    logf.pack(side="bottom", fill="x", padx=12, pady=(0, 10))
    out_row2.pack(side="bottom", fill="x")
    out_row.pack(side="bottom", fill="x")
    ops.pack(side="bottom", fill="x")
    mid.pack_forget()
    mid.pack(fill="both", expand=True, padx=12, pady=(4, 6))

    def pump():
        try:
            while True:
                level, msg = log_q.get_nowait()
                if level == "__call__":
                    try:
                        msg()
                    except Exception as e:
                        append_log("界面刷新失败：%s" % e, "err")
                    continue
                if level == "__done__":
                    state["running"] = False
                    set_busy(False)
                    for b in action_buttons:
                        try:
                            b.config(state="normal")
                        except Exception:
                            pass
                    continue
                append_log(msg, "err" if level == "err" else "ok" if level == "ok" else None)
        except queue.Empty:
            pass
        root.after(120, pump)

    def load_pack(p):
        try:
            scan = scan_pack(p)
        except Exception as e:
            messagebox.showerror(APP_TITLE, "无法读取：%s" % e)
            return
        state["path"] = p
        state["scan"] = scan
        state["selected"] = set()
        state["aliases"] = load_names(p)
        rebuild_auto_names()
        state["icon_sig"] = None
        state["thumbs"] = {}
        state["sort"] = None
        path_var.set(p)
        try:
            kw_var.set("")
            f_engine.set("全部")
            f_gender.set("全部")
            f_avatar.set("全部")
            f_model.set("全部")
        except Exception:
            pass
        refresh_tree()
        if state.get("auto_names"):
            append_log("名称库：自动译出 %d 个名称（只影响列表显示，未写入包；要写入用「批量工具 → 按名称库批量改中文名和描述…」）"
                       % len(state["auto_names"]))
        if scan["mode"] == "config":
            append_log("已载入 %s：%d 个音色 / %d 个标签（%s）" % (
                os.path.basename(p), len(scan["items"]), len(scan["engines"]),
                ", ".join(scan["engines"])))
        elif scan["mode"] == "folder":
            append_log("已载入 %s：%d 个目录音色" % (os.path.basename(p), len(scan["items"])))
        else:
            append_log("已载入 %s，但没识别到音色结构" % os.path.basename(p), "err")

    def focus_search(event=None):
        kw_entry.focus_set()
        kw_entry.selection_range(0, "end")
        return "break"

    def reload_current(event=None):
        if state.get("path"):
            load_pack(state["path"])
        return "break"

    def escape_action(event=None):
        if kw_var.get():
            kw_var.set("")
            return "break"
        if state["selected"]:
            state["selected"].clear()
            refresh_tree()
            return "break"

    def select_all_visible(event=None):
        visible = {it["key"] for it in visible_items()}
        if keep_sel_var.get():
            state["selected"].update(visible)
        else:
            state["selected"] = visible
        refresh_tree()
        return "break"

    def toggle_focused(event=None):
        sel = tree.selection()
        if sel:
            toggle(sel[0])
        return "break"

    def edit_focused(event=None):
        sel = tree.selection()
        if sel:
            do_edit(sel[0])
        return "break"

    root.bind("<Control-f>", focus_search)
    root.bind("<Control-l>", lambda e: (path_entry.focus_set(),
                                        path_entry.selection_range(0, "end"), "break")[-1])
    root.bind("<F5>", reload_current)
    root.bind("<Escape>", escape_action)
    tree.bind("<Control-a>", select_all_visible)
    tree.bind("<space>", toggle_focused)
    tree.bind("<Return>", edit_focused)

    def ctx_target():
        sel = tree.selection()
        return sel[0] if sel else None

    ctx = tk.Menu(root, tearoff=0)
    ctx.add_command(label="编辑名称/ID…", command=lambda: (ctx_target() and do_edit(ctx_target())))
    ctx.add_command(label="更换头像…", command=lambda: (ctx_target() and do_replace_avatar()))
    ctx.add_command(label="删除当前音色…", command=lambda: (ctx_target() and do_drop_one(ctx_target())))
    ctx.add_command(label="按名称库改当前音色名和描述…", command=lambda: (ctx_target() and do_name_library(ctx_target())))
    ctx.add_separator()

    def ctx_copy(field):
        k = ctx_target()
        it = item_of(k) if k else None
        if not it:
            return
        if field == "name":
            text = (state.get("aliases", {}).get(k)
                    or state.get("auto_names", {}).get(k)
                    or it.get("name") or it.get("code") or "")
        else:
            text = it.get(field) or ""
        root.clipboard_clear()
        root.clipboard_append(text)

    ctx.add_command(label="复制代号", command=lambda: ctx_copy("code"))
    ctx.add_command(label="复制名称", command=lambda: ctx_copy("name"))
    ctx.add_separator()
    ctx.add_command(label="勾选 / 取消勾选", command=lambda: (ctx_target() and toggle(ctx_target())))

    def show_ctx(event):
        row = tree.identify_row(event.y)
        if not row:
            return "break"
        tree.selection_set(row)
        show_preview(row)
        try:
            ctx.tk_popup(event.x_root, event.y_root)
        finally:
            ctx.grab_release()
        return "break"

    tree.bind("<Button-3>", show_ctx)

    cli = [a for a in sys.argv[1:] if not a.startswith("--") and os.path.exists(a)]
    if cli:
        root.after(200, lambda: load_pack(cli[0]))

    pump()

    if uitest:
        def _report():
            try:
                rows = tree.get_children()
                print("WINDOW:", root.title(), root.winfo_geometry(), root.state())
                print("DROP_OK:", bool(getattr(root, "_drop_hwnd", None)))
                try:
                    import ctypes as _ct
                    from ctypes import wintypes as _wt
                    _h = getattr(root, "_drop_hwnd", None)
                    _p = _ct.windll.user32.GetParent(
                        _wt.HWND(root.winfo_id()))
                    print("DROP_HWND:", int(getattr(_h, "value", _h) or 0),
                          "PARENT_NOW:", int(_p or 0))
                except Exception as _ex:
                    print("DROP_HWND_ERR:", _ex)
                print("MODE:", (state["scan"] or {}).get("mode"))
                print("ROWS:", len(rows))
                if rows:
                    print("ROW0:", tree.item(rows[0], "values"))
                    print("ROWS_WITH_IMAGE:", sum(1 for r in rows if tree.item(r, "image")))
                    tree.selection_set(rows[0])
                    root.update()
                    print("PREVIEW:", prev_info.get("1.0", "end-1c").replace("\n", " | "))
                if "--keeptest" in sys.argv and state["scan"] and len(state["scan"]["items"]) >= 2:
                    kt_items = state["scan"]["items"]
                    kt_a, kt_b = kt_items[0], kt_items[1]

                    def _kt_wait():
                        kt_end = time.time() + 0.8
                        while time.time() < kt_end:
                            root.update()
                            time.sleep(0.02)

                    state["selected"] = {kt_a["key"]}
                    kw_var.set(kt_a["code"])
                    _kt_wait()
                    print("KEEPTEST_FIRST:", len(state["selected"]),
                          kt_a["key"] in state["selected"])
                    kw_var.set(kt_b["code"])
                    _kt_wait()
                    print("KEEPTEST_SWITCH:", len(state["selected"]),
                          kt_a["key"] in state["selected"])
                    keep_sel_var.set(False)
                    set_keep_selected()
                    kw_var.set("")
                    _kt_wait()
                    print("KEEPTEST_OFF:", len(state["selected"]))
                    keep_sel_var.set(True)
                    set_keep_selected()
                    state["selected"] = set()
                    refresh_tree()
                if "--nametest" in sys.argv:
                    old_ask = messagebox.askyesno
                    messagebox.askyesno = lambda *a, **k: True
                    try:
                        do_name_library(force_all=True)
                    finally:
                        messagebox.askyesno = old_ask
                    deadline = time.time() + 60
                    while state.get("running") and time.time() < deadline:
                        root.update()
                        time.sleep(0.05)
                    root.update()
                    print("NAMETEST_DONE")
                print("INFO:", info_lbl.cget("text"))
                print("ENGINES:", (state["scan"] or {}).get("engines"))
                if "--filtertest" in sys.argv:
                    kw_var.set("大叔")
                    refresh_tree()
                    root.update()
                    print("FILTER_ROWS:", len(tree.get_children()))
                    kw_var.set("")
                    f_avatar.set("有头像")
                    refresh_tree()
                    root.update()
                    print("FILTER_AVATAR_ROWS:", len(tree.get_children()))
                    f_avatar.set("全部")
                    refresh_tree()
                    root.update()
                if "--batchtest" in sys.argv:
                    for r in rows[:3]:
                        state["selected"].add(r)
                    refresh_tree()
                    root.update()
                    do_batch_fields()
                    root.update()
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    print("BATCH_DIALOGS:", [t.title() for t in tops])
                    for t in tops:
                        t.destroy()
                    root.update()
                if "--tagtest" in sys.argv:
                    do_engines()
                    root.update()
                    tops = [w for w in root.winfo_children()
                            if isinstance(w, tk.Toplevel)
                            and w.title().startswith("标签管理")]
                    print("TAG_DIALOGS:", [t.title() for t in tops])
                    if tops:
                        def _walk(w):
                            for c in w.winfo_children():
                                if isinstance(c, ttk.Button):
                                    print("TAG_BTN:", c.cget("text"))
                                _walk(c)
                        _walk(tops[0])
                        tops[0].destroy()
                    root.update()
                if "--mergetest" in sys.argv:
                    do_merge_packs()
                    end = time.time() + 12
                    tops = []
                    while time.time() < end:
                        root.update()
                        tops = [w for w in root.winfo_children()
                                if isinstance(w, tk.Toplevel)
                                and "合并预览" in w.title()]
                        if tops:
                            break
                        time.sleep(0.1)
                    print("MERGE_DIALOGS:", [t.title() for t in tops])
                    if tops:
                        t = tops[0]
                        t.lift()
                        try:
                            t.attributes("-topmost", True)
                            t.focus_force()
                        except Exception:
                            pass
                        t.update_idletasks()
                        t.update()
                        time.sleep(0.3)
                        if "--mergeshot" in sys.argv:
                            out = sys.argv[sys.argv.index("--mergeshot") + 1]
                            try:
                                from PIL import ImageGrab
                                x, y = t.winfo_rootx(), t.winfo_rooty()
                                w, h = t.winfo_width(), t.winfo_height()
                                im = ImageGrab.grab(bbox=(x, y, x + w, y + h))
                                im.save(out)
                                print("MERGE_SHOT:", out, im.size)
                            except Exception as e:
                                print("MERGE_SHOT_ERR:", e)
                        if "--mergerun" in sys.argv:
                            def _find_button(w):
                                for c in w.winfo_children():
                                    if isinstance(c, ttk.Button) and (
                                            "合并" in c.cget("text") or "选择输出" in c.cget("text")):
                                        return c
                                    got = _find_button(c)
                                    if got is not None:
                                        return got
                                return None
                            btn = _find_button(t)
                            print("MERGE_BUTTON:", bool(btn))
                            if btn is not None:
                                btn.invoke()
                                end2 = time.time() + 90
                                while time.time() < end2:
                                    root.update()
                                    if (not t.winfo_exists()) and state.get("path"):
                                        break
                                    time.sleep(0.1)
                                print("MERGE_RUN_PATH:", state.get("path"))
                        try:
                            t.destroy()
                        except Exception:
                            pass
                    root.update()
                if "--dlgtest" in sys.argv and rows:
                    tree.selection_set(rows[0])
                    show_preview(rows[0])
                    do_edit(rows[0])
                    root.update()
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    print("DIALOGS:", [t.title() for t in tops])
                    for t in tops:
                        t.destroy()
                    root.update()
                    do_edit(is_new=True)
                    root.update()
                    tops2 = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    print("NEW_DIALOGS:", [t.title() for t in tops2])
                    for t in tops2:
                        t.destroy()
                    print("DIALOG_TEST_OK")
                if "--labeltest" in sys.argv and rows:
                    # 回归：只改标签名、不改其它字段，点“确认”必须写回 engines.yaml
                    first = state["scan"]["items"][0]
                    old_label = (state["scan"].get("engine_labels") or {}).get(first["engine"], "")
                    new_label = old_label + "_测试"
                    tree.selection_set(rows[0])
                    show_preview(rows[0])
                    do_edit(rows[0])
                    root.update()
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    found = {"entry": None, "button": None}
                    if tops:
                        def _walk_label(w):
                            for c in w.winfo_children():
                                if found["entry"] is None and isinstance(c, ttk.Entry) and c.get() == old_label:
                                    found["entry"] = c
                                if found["button"] is None and isinstance(c, ttk.Button) and c.cget("text") == "确认":
                                    found["button"] = c
                                _walk_label(c)
                        _walk_label(tops[0])
                    print("LABELTEST_FOUND:", bool(found["entry"]), bool(found["button"]),
                          "OLD:", old_label)
                    if found["entry"] is not None and found["button"] is not None:
                        found["entry"].delete(0, "end")
                        found["entry"].insert(0, new_label)
                        root.update()
                        old_ask = messagebox.askyesno
                        old_err = messagebox.showerror
                        messagebox.askyesno = lambda *a, **k: True
                        messagebox.showerror = lambda *a, **k: print("LABELTEST_ERR:", a[1] if len(a) > 1 else a)
                        try:
                            found["button"].invoke()
                        finally:
                            messagebox.askyesno = old_ask
                            messagebox.showerror = old_err
                        root.update()
                        got = (state["scan"].get("engine_labels") or {}).get(first["engine"], "")
                        print("LABELTEST_RESULT:", got, "OK:", got == new_label)
                    for t in [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]:
                        try:
                            t.destroy()
                        except Exception:
                            pass
                    root.update()
                if "--aliastest" in sys.argv and rows:
                    # 回归：只改备注名、不改其它字段，点“确认”必须写回 names.json
                    target = state["scan"]["items"][0]
                    target_key = target["key"]
                    old_alias = (state.get("aliases") or {}).get(target_key, "")
                    new_alias = (old_alias + "_测试") if old_alias else "测试备注"
                    show_preview(rows[0])
                    do_edit(rows[0])
                    root.update()
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    found = {"entry": None, "button": None}
                    if tops:
                        def _walk_alias(w):
                            for c in w.winfo_children():
                                try:
                                    gi = c.grid_info()
                                except Exception:
                                    gi = {}
                                if (found["entry"] is None and isinstance(c, ttk.Entry)
                                        and str(gi.get("row")) == "9"
                                        and str(gi.get("column")) == "1"):
                                    found["entry"] = c
                                if (found["button"] is None and isinstance(c, ttk.Button)
                                        and c.cget("text") == "确认"):
                                    found["button"] = c
                                _walk_alias(c)
                        _walk_alias(tops[0])
                    print("ALIASTEST_FOUND:", bool(found["entry"]), bool(found["button"]),
                          "OLD:", old_alias)
                    if found["entry"] is not None and found["button"] is not None:
                        found["entry"].delete(0, "end")
                        found["entry"].insert(0, new_alias)
                        root.update()
                        old_ask = messagebox.askyesno
                        old_err = messagebox.showerror
                        messagebox.askyesno = lambda *a, **k: True
                        messagebox.showerror = lambda *a, **k: print("ALIASTEST_ERR:", a[1] if len(a) > 1 else a)
                        try:
                            found["button"].invoke()
                        finally:
                            messagebox.askyesno = old_ask
                            messagebox.showerror = old_err
                        root.update()
                        got = (state.get("aliases") or {}).get(target_key, "")
                        print("ALIASTEST_RESULT:", got, "OK:", got == new_alias)
                    for t in [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]:
                        try:
                            t.destroy()
                        except Exception:
                            pass
                    root.update()
                if "--avatartest" in sys.argv and rows:
                    # 回归：只换头像、不改其它字段，点“确认”必须真正写进包
                    target = state["scan"]["items"][0]
                    before_entry = target.get("avatar_entry") or ""
                    try:
                        with zipfile.ZipFile(state["scan"]["path"]) as z:
                            before_avatar = z.read(before_entry) if before_entry in z.namelist() else b""
                    except Exception:
                        before_avatar = b""
                    avatar_src = os.path.join("docs", "screenshot-main-v328.png")
                    show_preview(rows[0])
                    do_edit(rows[0])
                    root.update()
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    found = {"pick": None, "button": None}
                    if tops:
                        def _walk_avatar(w):
                            for c in w.winfo_children():
                                if (found["pick"] is None and isinstance(c, ttk.Button)
                                        and c.cget("text").startswith("选择头像图片")):
                                    found["pick"] = c
                                if (found["button"] is None and isinstance(c, ttk.Button)
                                        and c.cget("text") == "确认"):
                                    found["button"] = c
                                _walk_avatar(c)
                        _walk_avatar(tops[0])
                    print("AVATARTEST_FOUND:", bool(found["pick"]), bool(found["button"]))
                    if found["pick"] is not None and found["button"] is not None:
                        old_pick = filedialog.askopenfilename
                        old_ask = messagebox.askyesno
                        old_err = messagebox.showerror
                        filedialog.askopenfilename = lambda *a, **k: os.path.abspath(avatar_src)
                        messagebox.askyesno = lambda *a, **k: True
                        messagebox.showerror = lambda *a, **k: print("AVATARTEST_ERR:", a[1] if len(a) > 1 else a)
                        try:
                            found["pick"].invoke()
                            root.update()
                            found["button"].invoke()
                        finally:
                            filedialog.askopenfilename = old_pick
                            messagebox.askyesno = old_ask
                            messagebox.showerror = old_err
                        root.update()
                        target2 = next((x for x in state["scan"]["items"] if x["key"] == target["key"]), None)
                        after_entry = (target2 or {}).get("avatar_entry") or before_entry
                        try:
                            with zipfile.ZipFile(state["scan"]["path"]) as z:
                                after_avatar = z.read(after_entry) if after_entry in z.namelist() else b""
                        except Exception:
                            after_avatar = b""
                        print("AVATARTEST_RESULT:", after_entry,
                              "OK:", bool(after_avatar) and after_avatar != before_avatar)
                    for t in [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]:
                        try:
                            t.destroy()
                        except Exception:
                            pass
                    root.update()
                if "--batchtest" in sys.argv and rows:
                    # 回归：勾选第一行，批量把语速改成 1.2，确认后必须写进 config
                    target = state["scan"]["items"][0]
                    state["selected"] = {target["key"]}
                    refresh_tree()
                    root.update()
                    do_batch_fields()
                    root.update()
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    found = {"speed": None, "button": None}
                    if tops:
                        def _walk_batch(w):
                            for c in w.winfo_children():
                                try:
                                    gi = c.grid_info()
                                except Exception:
                                    gi = {}
                                if (found["speed"] is None and isinstance(c, ttk.Combobox)
                                        and str(gi.get("row")) == "5"
                                        and str(gi.get("column")) == "1"):
                                    found["speed"] = c
                                if (found["button"] is None and isinstance(c, ttk.Button)
                                        and c.cget("text") == "确认修改"):
                                    found["button"] = c
                                _walk_batch(c)
                        _walk_batch(tops[-1])
                    print("BATCHTEST_FOUND:", bool(found["speed"]), bool(found["button"]))
                    if found["speed"] is not None and found["button"] is not None:
                        found["speed"].set("1.2")
                        old_ask = messagebox.askyesno
                        old_err = messagebox.showerror
                        messagebox.askyesno = lambda *a, **k: True
                        messagebox.showerror = lambda *a, **k: print("BATCHTEST_ERR:", a[1] if len(a) > 1 else a)
                        try:
                            found["button"].invoke()
                        finally:
                            messagebox.askyesno = old_ask
                            messagebox.showerror = old_err
                        deadline = time.time() + 10
                        while state.get("running") and time.time() < deadline:
                            root.update()
                            time.sleep(0.05)
                        root.update()
                        got = next((x for x in state["scan"]["items"]
                                    if x["key"] == target["key"]), {})
                        print("BATCHTEST_RESULT:", got.get("speed"), "OK:", got.get("speed") == "1.2")
                    for t in [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]:
                        try:
                            t.destroy()
                        except Exception:
                            pass
                    root.update()
                if "--dlgshot" in sys.argv and rows:
                    idx = 0
                    if "--row" in sys.argv:
                        try:
                            idx = int(sys.argv[sys.argv.index("--row") + 1])
                        except Exception:
                            idx = 0
                    idx = max(0, min(idx, len(rows) - 1))
                    tree.selection_set(rows[idx])
                    do_edit(is_new=("--dlgnew" in sys.argv))
                    root.update()
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    if tops:
                        t = tops[0]
                        t.lift()
                        try:
                            t.attributes("-topmost", True)
                            t.focus_force()
                        except Exception:
                            pass
                        t.update_idletasks()
                        t.update()
                        time.sleep(0.4)
                        root.update()
                        x, y = t.winfo_rootx(), t.winfo_rooty()
                        w, h = t.winfo_width(), t.winfo_height()
                        out = sys.argv[sys.argv.index("--dlgshot") + 1]
                        try:
                            from PIL import ImageGrab
                            im = ImageGrab.grab(bbox=(x, y, x + w, y + h))
                            im.save(out)
                            print("SHOT:", out, im.size)
                        except Exception as e:
                            print("SHOT_ERR:", e)
                        t.destroy()
                if "--engshot" in sys.argv:
                    do_engines()
                    end = time.time() + 1.2
                    while time.time() < end:
                        root.update()
                        time.sleep(0.05)
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    if tops:
                        t = tops[-1]
                        t.lift()
                        try:
                            t.attributes("-topmost", True)
                            t.focus_force()
                        except Exception:
                            pass
                        t.update_idletasks()
                        t.update()
                        time.sleep(0.4)
                        t.update()
                        out = sys.argv[sys.argv.index("--engshot") + 1]
                        try:
                            from PIL import ImageGrab
                            ImageGrab.grab(bbox=(t.winfo_rootx(), t.winfo_rooty(),
                                                 t.winfo_rootx() + t.winfo_width(),
                                                 t.winfo_rooty() + t.winfo_height())).save(out)
                            print("ENGSHOT:", out)
                        except Exception as e:
                            print("ENGSHOT_ERR:", e)
                        t.destroy()
                if "--galleryshot" in sys.argv:
                    do_gallery()
                    end = time.time() + 5
                    while time.time() < end:
                        root.update()
                        time.sleep(0.05)
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)
                            and w.title().startswith("素材库头像")]
                    if tops:
                        t = tops[-1]
                        t.update_idletasks()
                        t.update()
                        time.sleep(0.3)
                        t.update()
                        out = sys.argv[sys.argv.index("--galleryshot") + 1]
                        try:
                            from PIL import ImageGrab
                            ImageGrab.grab(bbox=(t.winfo_rootx(), t.winfo_rooty(),
                                                 t.winfo_rootx() + t.winfo_width(),
                                                 t.winfo_rooty() + t.winfo_height())).save(out)
                            print("GALLERYSHOT:", out)
                        except Exception as e:
                            print("GALLERYSHOT_ERR:", e)
                        t.destroy()
                if "--checkshot" in sys.argv:
                    do_check()
                    end = time.time() + 4
                    while time.time() < end:
                        root.update()
                        time.sleep(0.05)
                    tops = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)]
                    if tops:
                        t = tops[0]
                        t.update_idletasks()
                        t.update()
                        time.sleep(0.3)
                        t.update()
                        x, y = t.winfo_rootx(), t.winfo_rooty()
                        w, h = t.winfo_width(), t.winfo_height()
                        out = sys.argv[sys.argv.index("--checkshot") + 1]
                        try:
                            from PIL import ImageGrab
                            im = ImageGrab.grab(bbox=(x, y, x + w, y + h))
                            im.save(out)
                            print("CHECKSHOT:", out, im.size)
                        except Exception as e:
                            print("CHECKSHOT_ERR:", e)
                        t.destroy()
                if "--selectfirst" in sys.argv and rows:
                    tree.selection_set(rows[0])
                    tree.focus(rows[0])
                    show_preview(rows[0])
                    root.update_idletasks()
                    root.update()
                if "--winshot" in sys.argv:
                    root.lift()
                    try:
                        root.attributes("-topmost", True)
                        root.focus_force()
                    except Exception:
                        pass
                    root.update_idletasks()
                    root.update()
                    time.sleep(0.3)
                    root.update()
                    x, y = root.winfo_rootx(), root.winfo_rooty()
                    w, h = root.winfo_width(), root.winfo_height()
                    out = sys.argv[sys.argv.index("--winshot") + 1]
                    try:
                        from PIL import ImageGrab
                        ImageGrab.grab(bbox=(x, y, x + w, y + h)).save(out)
                        print("WINSHOT:", out)
                    except Exception as e:
                        print("WINSHOT_ERR:", e)
            finally:
                root.destroy()

        root.after(2000, _report)

    root.mainloop()


# --------------------------------------------------------------------------
# 目录包头像（老格式）
# --------------------------------------------------------------------------

def prepare_avatar(data, ext):
    """把任意图片规整成头像：超过 512px 缩略，按目标扩展名重新编码，返回 (bytes, ext)。"""
    ext = (ext or "").lower()
    if ext not in IMAGE_EXTS:
        ext = ".png"
    if Image is None:
        return data, ext
    im = Image.open(io.BytesIO(data))
    im.load()
    if max(im.size) > 512:
        im.thumbnail((512, 512))
    fmt = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".gif": "GIF",
           ".webp": "WEBP", ".bmp": "BMP"}.get(ext, "PNG")
    if fmt in ("JPEG", "BMP") and im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGB")
    buf = io.BytesIO()
    im.save(buf, format=fmt)
    return buf.getvalue(), ext


def encode_image(data, ext):
    ext = ext.lower()
    if Image is None:
        is_png = data[:8] == b"\x89PNG\r\n\x1a\n"
        is_gif = data[:6] in (b"GIF87a", b"GIF89a")
        if (ext == ".png" and is_png) or (ext == ".gif" and is_gif):
            return data
        raise RuntimeError("缺少 Pillow，无法转换该图片格式，请用 PNG")
    im = Image.open(io.BytesIO(data))
    im.load()
    fmt = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".gif": "GIF",
           ".webp": "WEBP", ".bmp": "BMP"}.get(ext, "PNG")
    if fmt in ("JPEG", "BMP") and im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGB")
    buf = io.BytesIO()
    im.save(buf, format=fmt)
    return buf.getvalue()


def replace_icon_folder(src, vid, image_bytes):
    """老式 voices/<ID>/ 包：替换/新建该音色目录下的 icon.png。"""
    with zipfile.ZipFile(src) as z:
        infos = z.infolist()
    layout = detect_layout([i.filename for i in infos])
    if layout is None:
        raise ValueError("未能识别包内音色目录")
    pre = layout["pre"]
    real = None
    for v in layout["ids"]:
        if v.lower() == vid.lower():
            real = v
            break
    if real is None:
        raise ValueError("包内没有该音色")

    cur = []
    for info in infos:
        n = info.filename
        if n.endswith("/"):
            continue
        if n.startswith(pre + real + "/") and n.lower().endswith(IMAGE_EXTS):
            cur.append({"entry": n, "size": info.file_size})
    cur.sort(key=_icon_sort_key)
    target = cur[0]["entry"] if cur else (pre + real + "/icon.png")

    tmp = src + ".tmp"
    zin = zipfile.ZipFile(src)
    replaced = False
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename == target:
                    zout.writestr(info, image_bytes)
                    replaced = True
                else:
                    zout.writestr(info, b"" if info.is_dir() else zin.read(info))
            if not replaced:
                zi = zipfile.ZipInfo(target)
                zi.date_time = time.localtime()[:6]
                zi.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(zi, image_bytes)
    finally:
        zin.close()
    os.replace(tmp, src)
    return target


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        try:
            _s.reconfigure(errors="replace")
        except Exception:
            pass
    if "--selftest" in sys.argv:
        if getattr(sys, "frozen", False):
            try:
                sys.stdout = open("selftest_exe.txt", "w", encoding="utf-8")
            except Exception:
                pass
        elif sys.stdout is None:
            try:
                sys.stdout = open("selftest_exe.txt", "w", encoding="utf-8")
            except Exception:
                pass
        sys.exit(self_test())
    main_gui(uitest="--uitest" in sys.argv)

