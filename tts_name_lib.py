# -*- coding: utf-8 -*-
"""中文 TTS 发音人名称库：拼音 / 代号 -> 中文名、音色、描述。

名称库格式（后两段可选）：
    平台|拼音|中文名|代号|音色|描述

例如：
    讯飞|lingbosong|聆伯松|lingbosong|成年男声|老年男声、反派老人
    微软|xiaoxiao|晓晓|zh-CN-XiaoxiaoNeural|成年女声|温暖亲切

设计原则：
1. 同一个拼音在不同平台可能对应不同中文名（例如 xiaoyan：讯飞小燕、微软晓颜），
   所以优先按“平台 + 代号/拼音”查；平台没命中时，再采用全局唯一结果。
2. 有歧义时返回 None，不猜，避免把音色改错。
3. 名称库是普通文本，用户可以在 exe 同目录放一份《中文TTS发音人名称库.txt》覆盖/扩充。
"""

import os
import re
import sys
import unicodedata

LIB_FILENAME = "中文TTS发音人名称库.txt"

DEFAULT_NAME_LIB_TEXT = """
# 内置兜底条目；完整名称库见同目录《中文TTS发音人名称库.txt》
微软|xiaoxiao|晓晓|zh-CN-XiaoxiaoNeural
微软|xiaochen|晓辰|zh-CN-XiaochenNeural
微软|xiaohan|晓涵|zh-CN-XiaohanNeural
微软|xiaomeng|晓梦|zh-CN-XiaomengNeural
微软|xiaomo|晓墨|zh-CN-XiaomoNeural
微软|xiaoqiu|晓秋|zh-CN-XiaoqiuNeural
微软|xiaorou|晓柔|zh-CN-XiaorouNeural
微软|xiaorui|晓睿|zh-CN-XiaoruiNeural
微软|xiaoshuang|晓双|zh-CN-XiaoshuangNeural
微软|xiaoyan|晓颜|zh-CN-XiaoyanNeural
微软|xiaoyou|晓悠|zh-CN-XiaoyouNeural
微软|xiaoyu|晓宇|zh-CN-XiaoyuMultilingualNeural
微软|xiaozhen|晓甄|zh-CN-XiaozhenNeural
微软|xiaoyi|晓伊|zh-CN-XiaoyiNeural
微软|yunxi|云希|zh-CN-YunxiNeural
微软|yunjian|云健|zh-CN-YunjianNeural
微软|yunyang|云扬|zh-CN-YunyangNeural
微软|yunfeng|云枫|zh-CN-YunfengNeural
微软|yunhao|云皓|zh-CN-YunhaoNeural
微软|yunjie|云杰|zh-CN-YunjieNeural
微软|yunxia|云夏|zh-CN-YunxiaNeural
微软|yunye|云野|zh-CN-YunyeNeural
微软|yunze|云泽|zh-CN-YunzeNeural
微软|yunfan|云帆|zh-CN-YunfanMultilingualNeural
微软|yunyi|云逸|zh-CN-YunyiMultilingualNeural
讯飞|xiaoyan|小燕|x_xiaoyan
讯飞|xiaofeng|小峰|x_xiaofeng
讯飞|xiaomeng|小梦|x_xiaomeng
讯飞|xiaoyuan|小媛|x_xiaoyuan
讯飞|xiaoxi|小溪|x_xiaoxi
讯飞|xiaoxue|小雪|x_xiaoxue
讯飞|jiuxu|许久|x_jiuxu
讯飞|xiaoqian|晓倩|x_xiaoqian
讯飞|xiaorong|小蓉|x_xiaorong
讯飞|xiaokun|小坤|x_xiaokun
讯飞|xiaobin|小彬|x_xiaobin
讯飞|xiaofang|芳芳|x_xiaofang
讯飞|xiaolin|晓琳|x_xiaolin
讯飞|yifeng|一峰|x_yifeng
讯飞|chongchong|虫虫|x_chongchong
讯飞|nannan|楠楠|x_nannan
讯飞|jiajia|嘉嘉|x_jiajia
讯飞|xiaoyu|小宇|x_xiaoyu
阿里|aiqi|艾琪|aiqi
阿里|aimei|艾美|aimei
阿里|aixuan|艾萱|aixuan
阿里|aixia|艾夏|aixia
阿里|daidai|黛黛|daidai
阿里|laotie|老铁|laotie
阿里|gebilaoli|隔壁老李|gebilaoli
阿里|ahu|阿虎|ahu
阿里|xiaoyun|小云|xiaoyun
阿里|xiaogang|小刚|xiaogang
阿里|xiaomeng|小梦|xiaomeng
阿里|xiaoqing|小晴|xiaoqing
阿里|xiaoyan|小颜|xiaoyan
阿里|xiaoya|小雅|xiaoya
阿里|xiaoting|小婷|xiaoting
阿里|xiaofang|小芳|xiaofang
阿里|xiaomei|小美|xiaomei
阿里|xiaona|小娜|xiaona
腾讯|zhiyu|智瑜|101001
腾讯|zhiling|智聆|101002
腾讯|zhimei|智美|101003
腾讯|zhitian|智甜|101004
腾讯|zhiwen|智雯|101005
腾讯|zhiyun|智云|101006
腾讯|zhiyan|智燕|101007
腾讯|zhidan|智丹|101008
腾讯|zhimeng|智萌|101009
腾讯|zhini|智妮|101010
腾讯|zhikang|智康|101011
华为|xiaoyi|小艺|xiaoyi
华为|xiaomei|小美|xiaomei
华为|xiaogang|小刚|xiaogang
华为|xiaoyan|小燕|xiaoyan
华为|xiaoya|小雅|xiaoya
华为|xiaoyun|小云|xiaoyun
华为|xiaofeng|小峰|xiaofeng
华为|xiaomeng|小梦|xiaomeng
华为|xiaojing|小静|xiaojing
华为|xiaoling|小玲|xiaoling
MiniMax|shaonv|少女|female-shaonv
MiniMax|yujie|御姐|female-yujie
MiniMax|chengshu|成熟女性|female-chengshu
MiniMax|tianmei|甜美女性|female-tianmei
MiniMax|qingse|青涩青年|male-qn-qingse
MiniMax|jingying|精英青年|male-qn-jingying
MiniMax|badao|霸道青年|male-qn-badao
MiniMax|daxuesheng|青年大学生|male-qn-daxuesheng
MiniMax|zhuchiren|男性主持人|presenter_male
MiniMax|zhuchirenv|女性主持人|presenter_female
MiniMax|youshusheng1|男性有声书1|audiobook_male_1
MiniMax|youshusheng2|男性有声书2|audiobook_male_2
MiniMax|youshunv1|女性有声书1|audiobook_female_1
MiniMax|youshunv2|女性有声书2|audiobook_female_2
MiniMax|congmingboy|聪明男童|clever_boy
MiniMax|keaiboy|可爱男童|cute_boy
MiniMax|mengmenggirl|萌萌女童|lovely_girl
MiniMax|xiaozhuqi|卡通猪小琪|cartoon_pig
MiniMax|qiaopi|俏皮萌妹|qiaopi_mengmei
MiniMax|wumei|妩媚御姐|wumei_yujie
搜狗|ruanmeng|软萌音|lvxiaobing
搜狗|yujie|御姐音|xiyue
搜狗|wenroushunv|温柔淑女|yaxinpro
搜狗|qinglangnansheng|清朗男声|xm2
搜狗|biaozhunnansheng|标准男声|qingfeng
搜狗|houhoudongnansheng|浑厚男声|amupro
搜狗|dongbeinvsheng|东北女声|dongbeif
搜狗|zhixingnv|知性女|yesen
搜狗|cixingnan|磁性男|nuze
搜狗|qingniannv|青年女|linglan
搜狗|qingniannan|青年男|yunlong
搜狗|qinggannv|情感女|shiexiaoman
搜狗|wenrounv|温柔女|yunfan
搜狗|shuaixingnan|率性男|kangge
百度|duxiaomei|度小美|0
百度|duxiaoyu|度小宇|1
百度|duxiaoyao|度逍遥|3
百度|duyaya|度丫丫|4
百度|duxiaojiao|度小娇|5
百度|dumiduo|度米朵|103
百度|dubowen|度博文|106
百度|duxiaotong|度小童|110
百度|duxiaomeng|度小萌|111
百度|duxiaolu|度小鹿|5118
百度|duxiaoxian|度小贤|4115
百度|duxiaomei|度小美|f7
百度|duxiaoyu|度小宇|m15
百度|duxiaoyao|度逍遥|yy
百度|duyaya|度丫丫|c1
百度|0|度小美|0
百度|1|度小宇|1
百度|3|度逍遥|3
百度|4|度丫丫|4
百度|5|度小娇|5
百度|103|度米朵|103
百度|106|度博文|106
百度|110|度小童|110
百度|111|度小萌|111
百度|5118|度小鹿|5118
百度|5003|度逍遥|5003
百度|4003|度逍遥|4003
百度|4115|度小贤|4115
DeepSeek|beike|贝壳|mira
DeepSeek|bailang|白浪|echo
DeepSeek|haixing|海星|stella
DeepSeek|anchao|暗潮|tide
UC|yuanbo|说书袁伯
UC|yunjie|话本云姐
UC|shuoshu_yuanbo|说书袁伯
UC|huaben_yunjie|话本云姐
起点|shuoshu_xiansheng|说书先生
起点|huli_xiaojie|狐狸小姐
起点|chenwen_dashu|沉稳大叔
起点|linjia_shaonv|邻家少女
起点|qingxing_xuezhang|清醒学长
起点|wenrou_xiaohua|温柔校花
起点|longaotian|龙傲天
起点|meijiaoniang|美娇娘
起点|qingleng_meinv|清冷美女
起点|wanglaoshi|王老师
番茄|chengshudashu|成熟大叔
番茄|kailangqingnian|开朗青年
番茄|wenroushunv|温柔淑女
番茄|tianmeishaonv|甜美少女音
番茄|qingliangqingshu|清亮青叔音
番茄|fengtimo|冯提莫少女音
番茄|wangmingjun|王明军
番茄|limanchao|李满超
QQ阅读|shuige|水哥
QQ阅读|wanshu|万叔
QQ阅读|xiaoyaozi|逍遥子
QQ阅读|ningning|宁宁
QQ阅读|xiaoxue|小雪
QQ阅读|yiping|一萍
QQ阅读|xiaoyuan|小媛
QQ阅读|gangge|刚哥
QQ阅读|xiaowei|小魏
QQ阅读|xiaojing|晓婧
QQ阅读|xiaoping|小萍
QQ阅读|xuxiaobao|许小宝
QQ阅读|xiaomei|小梅
QQ阅读|catherine|Catherine
QQ阅读|john|john
QQ阅读|xiaobin|小彬
飞卢|jingpinduobo|精品多播
飞卢|wuxianansheng|武侠男声
飞卢|chengshunansheng|成熟男声
飞卢|tianmeinvsheng|甜美女声
飞卢|luxiaoyao|卢逍遥
飞卢|luxiaoyu|卢小宇
飞卢|lubowen|卢博文
飞卢|luxiaomeng|卢小萌
飞卢|luxiaojiao|卢小娇
飞卢|luxiaolu|卢小鹿
小米|xinghe|星河
小米|mumian|木棉
小米|bingtang|冰糖
小米|moli|茉莉
小米|suda|苏打
小米|baihua|白桦
小米|mia|Mia
小米|chloe|Chloe
小米|milo|Milo
小米|dean|Dean
""".strip()


PLATFORM_ALIASES = {
    "微软": ("微软", "azure", "microsoft", "ms", "edge", "windows"),
    "讯飞": ("讯飞", "xfyun", "xunfei", "iflytek", "msctts", "xunfeiyun"),
    "百度": ("百度", "baidu", "bdetts", "bdtts", "baiduoffline"),
    "阿里": ("阿里", "aliyun", "alibaba", "ali", "nls"),
    "腾讯": ("腾讯", "tencent", "tencentcloud"),
    "豆包": ("豆包", "豆包语音", "doubao", "doubaovoice", "doubao-tts"),
    "火山": ("火山", "volcengine", "volc", "bytedance", "jianying", "剪映", "capcut"),
    "华为": ("华为", "huawei", "hw"),
    "MiniMax": ("minimax", "海螺", "hailuo"),
    "搜狗": ("搜狗", "sogou", "sougou", "sgtts", "sogouoffline"),
    "DeepSeek": ("deepseek", "深度求索"),
    "UC": ("UC", "UC浏览器", "ucbrowser", "ucweb", "uc手机浏览器"),
    "起点": ("起点", "起点读书", "qidian", "阅文起点"),
    "番茄": ("番茄", "番茄小说", "番茄阅读", "fanqie", "tomato"),
    "QQ阅读": ("QQ阅读", "QQ阅读器", "qqreader", "qqread", "qqyd", "qqyuedu"),
    "飞卢": ("飞卢", "飞卢小说", "feilu", "faloo"),
    "小米": ("小米", "小米阅读", "小爱", "小爱同学", "xiaomi", "mimo", "小爱语音"),
    "心智": ("心智", "心智语音", "xinzhi"),
    "爆裂都市": ("爆裂都市", "baoliedushi", "baolie"),
    "千问": ("千问", "通义千问", "qwen", "qwen-tts", "dashscope", "百炼", "阿里百炼"),
    "商汤": ("商汤", "sensecore", "sensenova", "sensetime", "日日新"),
    "云知声": ("云知声", "unisound", "hivoice", "udp"),
    "思必驰": ("思必驰", "aispeech", "dui", "duiopen"),
    "标贝": ("标贝", "标贝科技", "data-baker", "databaker", "标贝悦读"),
    "魔音工坊": ("魔音工坊", "出门问问", "moyin", "mobvoi", "meetvoice", "dupdub"),
    "海豚配音": ("海豚配音", "海豚Ai", "海豚AI", "TTS Online", "ttson", "ttson.cn", "dolphin"),
}

# 常见厂商前缀：Microsoft Xiaoxiao / Azure Yunxi / 讯飞小燕 等
_VENDOR_PREFIX = re.compile(
    r"^(microsoft|azure|iflytek|xfyun|xunfei|baidu|bdetts|aliyun|alibaba|tencent|volcengine|bytedance|doubao|huawei|minimax|sogou|sougou|deepseek|ucweb|ucbrowser|qidian|fanqie|qqreader|qqyd|qqyuedu|feilu|faloo|xiaomi|mimo|xinzhi|baoliedushi|baolie|qwen|dashscope|sensecore|sensenova|sensetime|unisound|hivoice|aispeech|databaker|moyin|mobvoi|ttson|dolphin|uc)[\s_\-\.]*",
    re.IGNORECASE)
_LOCALE_PREFIX = re.compile(r"^(zh|en|yue|wuu|ja|ko|cmn|yue)-[a-z]{2,3}-", re.IGNORECASE)
_PLACEHOLDERS = {"", "未配置", "未知", "无", "none", "null", "nan", "未命名", "请选择"}


def _s(value):
    return unicodedata.normalize("NFKC", str(value or "")).strip()


def clean_description(value):
    """去掉名称库里「豆包App；」这类平台前缀，只保留音色/风格描述。"""
    s = _s(value)
    s = re.sub(r"^\s*豆包\s*App\s*[；;]\s*", "", s, flags=re.IGNORECASE)
    return s.strip()


def _has_cjk(value):
    return any("\u4e00" <= ch <= "\u9fff" for ch in value or "")


def is_placeholder(value):
    return _s(value).casefold() in {x.casefold() for x in _PLACEHOLDERS}


def normalize_platform(value):
    s = _s(value).casefold()
    if not s:
        return ""
    for canonical, aliases in PLATFORM_ALIASES.items():
        for a in aliases:
            al = a.casefold()
            # 短别名（ms/ali/hw）只认完全相等，避免 msctts 被误判成微软
            if s == al or (len(al) >= 4 and al in s):
                return canonical
    return ""


def platform_from_engine(engine, label=""):
    """根据 MultiTTS 的引擎代码和页签名推断厂商；认不出返回空串。"""
    for value in (engine, label):
        p = normalize_platform(value)
        if p:
            return p
    return ""


def normalize_name(value):
    """把 XiaoXiao / zh-CN-XiaoxiaoNeural / x_xiaoyan / Xiao-Xiao 归一成 xiaoxiao 之类。"""
    s = _s(value)
    if not s:
        return ""
    s = re.sub(r"[\(（].*?[\)）]", "", s)
    s = s.split(":", 1)[0]
    s = re.sub(r"\.(jet|wav|mp3|ogg|pcm|bin|dat)$", "", s, flags=re.IGNORECASE)
    s = _VENDOR_PREFIX.sub("", s)
    s = _LOCALE_PREFIX.sub("", s)
    s = re.sub(r"(neural|multilingual|dragonhd.*|flash.*)$", "", s, flags=re.IGNORECASE)
    s = re.sub(r"^(x[_\-]|zh[_\-]|cn[_\-]|voice[_\-]|speaker[_\-])", "", s, flags=re.IGNORECASE)
    s = re.sub(r"[\s_\-\.]+", "", s)
    return s.casefold()


def normalize_code(value):
    """代号精确查用；同时保留可读的归一化结果。"""
    s = _s(value).casefold()
    s = re.sub(r"\s+", "", s)
    return s


class NameLibrary:
    def __init__(self, text=""):
        self.entries = []
        self.by_platform_key = {}
        self.by_platform_code = {}
        self.by_key = {}
        self.by_code = {}
        self._load(text or "")

    def _load(self, text):
        for raw in text.splitlines():
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            parts = [p.strip() for p in line.split("|")]
            if len(parts) < 3:
                continue
            platform = normalize_platform(parts[0])
            key = normalize_name(parts[1])
            cn = parts[2]
            code = parts[3] if len(parts) > 3 else ""
            voice = parts[4] if len(parts) > 4 else ""
            desc = clean_description(parts[5]) if len(parts) > 5 else ""
            if not key or not cn:
                continue
            entry = {"platform": platform, "key": key, "name": cn, "code": code,
                     "voice": voice, "desc": desc}
            self.entries.append(entry)
            if platform:
                if key:
                    self.by_platform_key.setdefault((platform, key), set()).add(cn)
                if code:
                    self.by_platform_code.setdefault((platform, normalize_code(code)), set()).add(cn)
            if key:
                self.by_key.setdefault(key, set()).add(cn)
            if code:
                self.by_code.setdefault(normalize_code(code), set()).add(cn)

    @staticmethod
    def _one(candidates):
        vals = {x for x in (candidates or set()) if x}
        return next(iter(vals)) if len(vals) == 1 else None

    def lookup(self, raw_name="", code="", platform=""):
        """返回唯一中文名；查不到或有歧义返回 None。"""
        plat = normalize_platform(platform)
        key = normalize_name(raw_name)
        code_key = normalize_code(code)
        # 1) 同平台、同代号最可靠（代号不会因语言写法不同而变）
        if plat and code_key:
            hit = self._one(self.by_platform_code.get((plat, code_key)))
            if hit:
                return hit
        # 2) 同平台、同拼音
        if plat and key:
            hit = self._one(self.by_platform_key.get((plat, key)))
            if hit:
                return hit
        # 3) 平台未命中/未知时，只在全局唯一时采用，避免 xiaoyan 这类冲突
        if code_key:
            hit = self._one(self.by_code.get(code_key))
            if hit:
                return hit
        if key:
            hit = self._one(self.by_key.get(key))
            if hit:
                return hit
        return None

    def lookup_entry(self, raw_name="", code="", platform=""):
        """返回唯一命中的完整条目（含音色/描述）；查不到或有歧义返回 None。"""
        plat = normalize_platform(platform)
        raw = _s(raw_name)
        key = normalize_name(raw)
        code_key = normalize_code(code)
        name = self.lookup(raw_name, code, plat)
        if not name:
            return None
        best = None
        best_score = -1
        for e in self.entries:
            if e["name"] != name:
                continue
            score = 0
            if plat and e["platform"] == plat:
                score += 2
                if code_key and normalize_code(e["code"]) == code_key:
                    score += 4
                if key and e["key"] == key:
                    score += 3
            if code_key and normalize_code(e["code"]) == code_key:
                score += 2
            if key and e["key"] == key:
                score += 1
            # 有音色/描述的同名条目优先，避免拿到空元数据
            if e.get("voice") or e.get("desc"):
                score += 0.5
            if score > best_score:
                best_score = score
                best = e
        return dict(best) if best else None


def _candidate_files():
    files = []
    env = (os.environ.get("MULTITTS_NAME_LIB") or "").strip()
    if env:
        files.append(os.path.abspath(os.path.expanduser(env)))
    if getattr(sys, "frozen", False):
        here = os.path.dirname(os.path.abspath(sys.executable))
        files.append(os.path.join(here, LIB_FILENAME))
        meipass = getattr(sys, "_MEIPASS", "")
        if meipass:
            files.append(os.path.join(meipass, LIB_FILENAME))
    else:
        here = os.path.dirname(os.path.abspath(__file__))
        files.append(os.path.join(here, LIB_FILENAME))
        files.append(os.path.join(os.getcwd(), LIB_FILENAME))
    # 去重且保持顺序
    out, seen = [], set()
    for p in files:
        p = os.path.abspath(p)
        if p not in seen:
            seen.add(p)
            out.append(p)
    return out


def library_path():
    for p in _candidate_files():
        if os.path.isfile(p):
            return p
    return ""


def load_name_library():
    """读取外部名称库；不存在时用内置兜底。外部同名条目会覆盖内置。"""
    parts = [DEFAULT_NAME_LIB_TEXT]
    path = library_path()
    if path:
        try:
            with open(path, "r", encoding="utf-8-sig") as fh:
                parts.append(fh.read())
        except Exception:
            pass
    return NameLibrary("\n".join(parts)), path


NAME_LIB, NAME_LIB_PATH = load_name_library()
