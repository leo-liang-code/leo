#!/usr/bin/env python3
"""Read-only DOCX style audit for sociology-research-review.

The script extracts visible text and lightweight formatting signals from a
.docx file. It does not modify the source document and uses only Python's
standard library so it can run in minimal Codex environments.
"""

from __future__ import annotations

import argparse
from collections import Counter
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
}


HEADING_PATTERNS = [
    re.compile(r"^[一二三四五六七八九十]+、.{1,40}$"),
    re.compile(r"^（[一二三四五六七八九十]+）.{1,40}$"),
    re.compile(r"^\d+[.．]\s*[^\d\s.%％].{0,40}$"),
    re.compile(r"^（\d+）.{1,40}$"),
]

CITATION_PATTERN = re.compile(
    r"[（(][^（）()]{1,30}[，,]?\s*(?:19|20)\d{2}(?:[/:：][^（）()]{1,12})?[）)]"
)
REF_YEAR_PATTERN = re.compile(r"(?:19|20)\d{2}")
REF_TAG_PATTERN = re.compile(r"\[[A-Z](?:/[A-Z]+)?\]")
CHINESE_CHAR_PATTERN = re.compile(r"[\u4e00-\u9fff]")
JAPANESE_CHAR_PATTERN = re.compile(r"[\u3040-\u30ff]")
LATIN_LEADING_PATTERN = re.compile(r"^[A-Za-z]")
STYLE_HEADING_NAME_PATTERN = re.compile(r"^(标题|標題|Heading)\s*[1-9一二三四五六七八九]?", re.IGNORECASE)

COMMON_SURNAME_PINYIN = {
    "白": "bai",
    "曹": "cao",
    "陈": "chen",
    "程": "cheng",
    "邓": "deng",
    "董": "dong",
    "杜": "du",
    "段": "duan",
    "方": "fang",
    "冯": "feng",
    "高": "gao",
    "郭": "guo",
    "韩": "han",
    "何": "he",
    "贺": "he",
    "黄": "huang",
    "胡": "hu",
    "姜": "jiang",
    "金": "jin",
    "李": "li",
    "梁": "liang",
    "林": "lin",
    "刘": "liu",
    "罗": "luo",
    "马": "ma",
    "任": "ren",
    "沈": "shen",
    "宋": "song",
    "孙": "sun",
    "唐": "tang",
    "王": "wang",
    "吴": "wu",
    "邢": "xing",
    "徐": "xu",
    "杨": "yang",
    "叶": "ye",
    "张": "zhang",
    "赵": "zhao",
    "郑": "zheng",
    "周": "zhou",
    "朱": "zhu",
}

PINYIN_INITIALS = {
    "啊阿吖嗄腌锕": "a",
    "八巴扒叭芭疤笆粑拔跋把靶坝爸罢霸吧鲅": "b",
    "擦嚓猜才材财裁采彩踩菜蔡参餐残蚕惭惨灿仓苍沧舱藏操曹槽草册侧厕测策层曾蹭叉插茶查茬察岔差柴豺搀掺缠产铲阐颤昌猖场尝常长偿肠厂敞畅唱倡超抄钞朝潮吵炒车扯彻撤尘臣沉陈晨衬称撑成呈承诚城乘程惩澄橙逞秤吃痴池迟驰持匙尺齿耻斥赤翅冲充虫崇宠抽仇绸畴酬稠愁筹丑臭出初除厨锄雏楚础储处触川穿传船喘串窗床闯创吹垂春纯唇醇蠢戳词瓷辞慈磁此次聪从丛凑粗促醋簇窜催崔摧脆翠村存寸搓撮错": "c",
    "搭达答打大呆代带待怠戴丹担单胆旦但诞弹淡蛋当党荡档刀叨导岛倒到盗稻悼道得德的灯登等邓低滴迪敌笛底抵地弟帝递第颠典点电店垫殿雕刁叼掉爹跌叠蝶丁盯叮钉顶鼎订定丢东冬董懂动栋洞都兜斗抖豆逗督毒读独堵赌杜肚度渡端短断锻段堆队对敦吨蹲盾顿多夺朵躲剁舵堕": "d",
    "俄额讹鹅蛾恶饿恩而儿耳二": "e",
    "发乏伐罚阀筏法珐帆番翻凡烦繁樊返范犯饭泛方坊芳防房妨肪仿访纺放飞非啡肥匪诽吠肺废费分芬纷坟焚粉奋份愤粪丰风枫封疯峰锋蜂逢冯缝讽凤奉佛否夫肤孵敷伏扶服浮符幅福俘抚府辅腐父付妇负附复赴副傅富腹覆": "f",
    "噶嘎该改概盖干甘杆肝赶敢感赣冈刚钢岗港杠高膏糕搞稿告哥歌戈鸽割革阁格葛隔个各给根跟更耕庚羹埂耿梗工弓公功攻供宫恭躬巩汞拱共贡勾沟钩狗构购够估咕姑孤辜古谷股鼓固故顾瓜刮寡挂乖拐怪关官冠观馆管惯灌罐光广逛规归龟闺轨鬼诡柜贵桂跪滚棍锅郭国果裹过": "g",
    "哈蛤孩海害含函寒韩喊汉汗旱翰航杭毫豪好号浩耗呵喝合何和河荷核贺赫黑痕很狠恨横衡轰哄烘红洪宏虹鸿侯喉猴吼后厚候呼乎忽狐胡壶湖蝴虎互户护花华滑化画话怀淮坏欢环还缓幻换唤患荒慌黄皇煌晃灰挥辉回毁悔汇会绘惠昏婚魂混活火伙或货获祸惑": "h",
    "击机肌饥鸡积基迹绩激及吉级即急疾集籍几己挤脊计记纪技忌际剂季既济继寂寄加夹佳家嘉甲价架假嫁尖坚间肩艰兼监煎减剪检简见件建健剑渐江姜将浆疆讲奖降交郊浇骄娇焦椒礁角脚搅缴叫教皆接街阶节杰洁结解姐届界借介今斤金津筋仅紧锦尽进近晋浸京惊晶精井景警境静敬镜究纠九久酒旧救就居拘狙局菊举矩句具剧据巨聚卷倦决绝觉掘爵军君均俊郡峻竣": "j",
    "卡开凯刊堪砍看康慷糠扛考烤靠科棵颗壳可渴克刻客课肯坑空孔恐控口扣枯哭苦库裤夸垮跨块快宽款狂况矿亏奎窥葵魁傀馈坤昆困扩阔": "k",
    "拉啦喇腊辣来莱赖兰拦栏蓝篮览懒烂郎狼廊朗浪捞劳牢老乐勒雷蕾类泪冷愣厘梨离犁漓理礼里李力历厉立丽利例俐莉粒连联廉莲脸练炼恋良凉梁粮两亮量辽疗聊料列烈裂林临邻淋琳磷凛吝赁灵铃陵零龄岭领令另溜刘流留柳六龙笼隆垄拢楼娄搂漏露卢庐芦炉陆录鹿碌路鲁吕旅屡律虑率绿乱卵掠略伦轮论罗萝逻锣箩裸洛络骆落驴": "l",
    "妈麻马玛码蚂骂吗埋买迈麦卖脉蛮满曼慢漫忙芒盲茫猫毛矛茅锚卯茂冒帽貌么没枚玫眉梅媒煤每美妹门闷们萌盟猛梦弥迷谜米密蜜眠绵棉免勉面苗描瞄秒妙庙灭民敏名明鸣命谬摸模膜摩磨魔抹末莫墨默谋某母亩牡姆木目牧墓幕慕": "m",
    "拿哪那纳娜乃奶耐男南难囊脑恼闹呢内嫩能尼泥你拟逆年念娘酿鸟尿捏您宁凝牛扭纽农浓弄奴努怒女暖虐挪诺懦": "n",
    "哦噢欧殴鸥偶呕藕": "o",
    "爬帕怕拍排牌派潘攀盘判叛盼旁庞胖抛炮跑泡陪培赔佩配喷盆朋棚蓬膨彭捧碰批披劈皮疲脾匹屁譬片偏篇骗漂飘票撇瞥拼贫频品聘平评凭苹瓶萍坡泼颇婆迫破剖扑铺葡菩蒲朴普谱七期欺妻漆齐其奇骑棋旗起企启气弃汽器恰洽千迁牵铅谦签前钱潜浅遣欠枪腔强墙抢悄桥侨乔巧俏切且窃亲秦琴勤青轻倾清情晴请庆穷秋丘求球区曲驱渠取娶去圈全权泉拳犬劝缺却确群": "p",
    "其起气齐奇期七千前钱强清青情秋区全权却群": "q",
    "然染让饶扰绕热人仁忍任认扔仍日荣容蓉融柔肉如儒乳辱入软阮蕊瑞润若": "r",
    "撒洒萨塞赛三伞散桑嗓丧扫嫂色森僧杀沙纱啥傻晒山杉衫删闪陕善扇伤商赏上烧少绍舌蛇舍设社射涉深身伸申神沈审婶甚渗升生声绳省圣胜盛师诗施湿十石时识实拾食史矢使始驶士氏世市示式事侍势视试饰室是适释收手首守寿受兽书舒输熟暑鼠属术束树述数刷耍衰摔甩帅双霜爽谁水睡顺说司丝私思斯撕死四寺似饲松宋送搜艘嗽苏俗素速宿诉塑酸算随虽岁孙损缩所锁": "s",
    "他她它塔踏台太态谈坛谭坦叹探汤唐堂塘躺烫涛逃桃陶讨套特疼腾踢提题体替天田填甜挑条跳贴铁听厅廷停庭挺通同铜童统痛偷头投透突图徒途涂土吐兔团推腿退吞托脱拓": "t",
    "挖哇娃瓦歪外弯湾丸完玩晚万王亡网往忘望危威微为围唯维伟伪尾委卫未位味胃谓温文闻纹稳问翁我窝卧握乌污屋无吴吾五午伍武舞务物误雾西吸希昔析息牺席习洗喜戏系细下吓夏先仙鲜闲贤弦显险现县线限相香箱湘乡详想响向象像消小晓笑校些歇协鞋写谢心辛欣新信星兴行醒幸性兄雄熊休修秀袖须虚需徐许序叙续宣悬旋选穴学雪寻巡询训迅压呀牙芽雅亚烟严言岩炎沿盐眼演厌宴验央杨羊阳扬仰养样腰邀摇遥咬要爷也冶野业叶页夜一衣医依伊移仪宜疑已以乙蚁义议亦异译易疫益谊意翼因阴音银引饮印英应营迎影硬永泳勇用优忧幽由邮油游友有又右幼于余鱼娱渔愚榆予与宇羽雨语玉育郁狱预域遇欲元员园原圆援源远愿院月越跃岳粤云匀允运蕴杂栽灾宰载再在咱暂赞脏葬遭糟早枣澡造则责择泽贼怎增赠扎渣闸眨炸摘宅窄债沾粘斩展占战站张章彰漳长掌涨丈仗帐胀障招找沼赵照罩召遮折哲者这浙针真珍诊枕阵振震争征睁蒸整正证郑政之支枝知织执直职止只旨纸志制治质中忠钟终肿种众周州舟洲轴肘帚咒昼朱珠株诸猪竹逐主煮嘱住助注驻柱祝著抓爪拽专砖转赚庄装壮状追准捉桌卓灼茁资姿滋子紫字自宗综总纵走奏租足族祖阻组钻嘴最罪尊昨左佐作坐座": "z",
}


def qn(tag: str) -> str:
    prefix, name = tag.split(":")
    return f"{{{NS[prefix]}}}{name}"


def text_of(node: ET.Element) -> str:
    parts = []
    for text in node.findall(".//w:t", NS):
        if text.text:
            parts.append(text.text)
    for tab in node.findall(".//w:tab", NS):
        tab.tail = tab.tail or ""
    return "".join(parts).strip()


def para_style(p: ET.Element) -> str | None:
    style = p.find("./w:pPr/w:pStyle", NS)
    if style is None:
        return None
    return style.attrib.get(qn("w:val"))


def read_style_name_map(zf: zipfile.ZipFile) -> dict[str, str]:
    styles = read_xml(zf, "word/styles.xml")
    if styles is None:
        return {}
    names: dict[str, str] = {}
    for style in styles.findall("./w:style", NS):
        style_id = style.attrib.get(qn("w:styleId"))
        name = style.find("./w:name", NS)
        if style_id and name is not None and name.attrib.get(qn("w:val")):
            names[style_id] = name.attrib[qn("w:val")]
    return names


def para_align(p: ET.Element) -> str | None:
    jc = p.find("./w:pPr/w:jc", NS)
    if jc is None:
        return None
    return jc.attrib.get(qn("w:val"))


def first_run_fonts(p: ET.Element) -> dict[str, str | None]:
    run = p.find("./w:r", NS)
    if run is None:
        return {"font_ascii": None, "font_east_asia": None, "size_half_points": None}
    fonts = run.find("./w:rPr/w:rFonts", NS)
    size = run.find("./w:rPr/w:sz", NS)
    return {
        "font_ascii": fonts.attrib.get(qn("w:ascii")) if fonts is not None else None,
        "font_east_asia": fonts.attrib.get(qn("w:eastAsia")) if fonts is not None else None,
        "size_half_points": size.attrib.get(qn("w:val")) if size is not None else None,
    }


def paragraph_numbering(
    p: ET.Element,
    numbering_map: dict[tuple[str | None, str | None], dict[str, str | None]],
    style_numbering_map: dict[str, dict[str, str | None]],
    style_id: str | None,
) -> dict[str, str | None]:
    num_pr = p.find("./w:pPr/w:numPr", NS)
    numbering_source = "paragraph"
    if num_pr is not None:
        num_id = num_pr.find("./w:numId", NS)
        ilvl = num_pr.find("./w:ilvl", NS)
        num_id_value = num_id.attrib.get(qn("w:val")) if num_id is not None else None
        ilvl_value = ilvl.attrib.get(qn("w:val")) if ilvl is not None else None
    elif style_id and style_id in style_numbering_map:
        style_numbering = style_numbering_map[style_id]
        num_id_value = style_numbering.get("num_id")
        ilvl_value = style_numbering.get("num_level")
        numbering_source = "style"
    else:
        return {
            "num_id": None,
            "num_level": None,
            "numbering_source": None,
            "numbering_text_pattern": None,
            "numbering_format": None,
            "display_number": None,
        }
    mapped = numbering_map.get((num_id_value, ilvl_value), {})
    return {
        "num_id": num_id_value,
        "num_level": ilvl_value,
        "numbering_source": numbering_source,
        "numbering_text_pattern": mapped.get("numbering_text_pattern"),
        "numbering_format": mapped.get("numbering_format"),
        "display_number": None,
    }


def dominant_run_format(p: ET.Element) -> dict[str, Any]:
    fonts = []
    east_asia_fonts = []
    sizes = []
    bold_count = 0
    italic_count = 0
    run_count = 0
    for run in p.findall("./w:r", NS):
        if not text_of(run):
            continue
        run_count += 1
        rpr = run.find("./w:rPr", NS)
        if rpr is None:
            continue
        rfonts = rpr.find("./w:rFonts", NS)
        if rfonts is not None:
            font_ascii = rfonts.attrib.get(qn("w:ascii"))
            font_east_asia = rfonts.attrib.get(qn("w:eastAsia"))
            if font_ascii:
                fonts.append(font_ascii)
            if font_east_asia:
                east_asia_fonts.append(font_east_asia)
        size = rpr.find("./w:sz", NS)
        if size is not None and size.attrib.get(qn("w:val")):
            sizes.append(size.attrib[qn("w:val")])
        if rpr.find("./w:b", NS) is not None:
            bold_count += 1
        if rpr.find("./w:i", NS) is not None:
            italic_count += 1

    def most_common(values: list[str]) -> str | None:
        return Counter(values).most_common(1)[0][0] if values else None

    return {
        "run_count": run_count,
        "dominant_font_ascii": most_common(fonts),
        "dominant_font_east_asia": most_common(east_asia_fonts),
        "dominant_size_half_points": most_common(sizes),
        "has_mixed_formatting": len(set(fonts + east_asia_fonts + sizes)) > 3,
        "bold_ratio": round(bold_count / run_count, 3) if run_count else None,
        "italic_ratio": round(italic_count / run_count, 3) if run_count else None,
    }


def is_heading_candidate(item: dict[str, Any]) -> bool:
    text = item["text"]
    style = item.get("style")
    style_name = item.get("style_name") or ""
    if not text:
        return False
    if style and "heading" in style.lower():
        return True
    if STYLE_HEADING_NAME_PATTERN.match(style_name):
        return True
    if item.get("numbering_source") == "style" and style in {"2", "3", "4"}:
        return True
    if item.get("numbering_source") == "paragraph" and not style:
        return False
    if any(pattern.match(text) for pattern in HEADING_PATTERNS):
        return True
    if item.get("num_id") and len(text) <= 28:
        if re.search(r"[%％]|\d+\.\d+|[:：；;。]$", text):
            return False
        if text.startswith(("假设", "模型", "变量", "成立", "不成立")):
            return False
        likely_section_word = re.search(
            r"(引言|问题|文献|理论|假设|数据|方法|变量|模型|结果|分析|讨论|结论|参考文献)",
            text,
        )
        likely_display = item.get("alignment") == "center" or (item.get("bold_ratio") or 0) >= 0.5
        if item.get("numbering_source") == "style" and item.get("style") in {"1", "2", "3", "4"}:
            likely_display = True
        if likely_section_word and likely_display:
            return True
        if item.get("numbering_text_pattern") and any(
            marker in item["numbering_text_pattern"] for marker in ("、", "）", ")")
        ) and likely_display:
            return True
    return False


def read_xml(zf: zipfile.ZipFile, name: str) -> ET.Element | None:
    try:
        return ET.fromstring(zf.read(name))
    except KeyError:
        return None


def read_numbering_map(zf: zipfile.ZipFile) -> dict[tuple[str | None, str | None], dict[str, str | None]]:
    numbering = read_xml(zf, "word/numbering.xml")
    if numbering is None:
        return {}

    abstract_levels: dict[tuple[str | None, str | None], dict[str, str | None]] = {}
    for abstract in numbering.findall("./w:abstractNum", NS):
        abstract_id = abstract.attrib.get(qn("w:abstractNumId"))
        for lvl in abstract.findall("./w:lvl", NS):
            ilvl = lvl.attrib.get(qn("w:ilvl"))
            lvl_text = lvl.find("./w:lvlText", NS)
            num_fmt = lvl.find("./w:numFmt", NS)
            abstract_levels[(abstract_id, ilvl)] = {
                "numbering_text_pattern": lvl_text.attrib.get(qn("w:val")) if lvl_text is not None else None,
                "numbering_format": num_fmt.attrib.get(qn("w:val")) if num_fmt is not None else None,
            }

    numbering_map: dict[tuple[str | None, str | None], dict[str, str | None]] = {}
    for num in numbering.findall("./w:num", NS):
        num_id = num.attrib.get(qn("w:numId"))
        abstract_ref = num.find("./w:abstractNumId", NS)
        abstract_id = abstract_ref.attrib.get(qn("w:val")) if abstract_ref is not None else None
        for (mapped_abstract_id, ilvl), info in abstract_levels.items():
            if mapped_abstract_id == abstract_id:
                numbering_map[(num_id, ilvl)] = info
    return numbering_map


def read_style_numbering_map(zf: zipfile.ZipFile) -> dict[str, dict[str, str | None]]:
    styles = read_xml(zf, "word/styles.xml")
    if styles is None:
        return {}
    style_map: dict[str, dict[str, str | None]] = {}
    for style in styles.findall("./w:style", NS):
        style_id = style.attrib.get(qn("w:styleId"))
        if not style_id:
            continue
        num_pr = style.find("./w:pPr/w:numPr", NS)
        if num_pr is None:
            continue
        num_id = num_pr.find("./w:numId", NS)
        ilvl = num_pr.find("./w:ilvl", NS)
        style_map[style_id] = {
            "num_id": num_id.attrib.get(qn("w:val")) if num_id is not None else None,
            "num_level": ilvl.attrib.get(qn("w:val")) if ilvl is not None else "0",
        }
    return style_map


def chinese_number(value: int) -> str:
    digits = "零一二三四五六七八九"
    if value <= 0:
        return str(value)
    if value < 10:
        return digits[value]
    if value == 10:
        return "十"
    if value < 20:
        return "十" + digits[value % 10]
    if value < 100:
        tens, ones = divmod(value, 10)
        return digits[tens] + "十" + (digits[ones] if ones else "")
    return str(value)


def format_counter(value: int, num_format: str | None) -> str:
    if num_format in {"chineseCounting", "chineseCountingThousand", "ideographDigital"}:
        return chinese_number(value)
    return str(value)


def apply_numbering_display(
    numbering: dict[str, str | None],
    counters: dict[str, list[int]],
) -> dict[str, str | None]:
    num_id = numbering.get("num_id")
    if not num_id:
        return numbering
    try:
        level = int(numbering.get("num_level") or "0")
    except ValueError:
        level = 0
    current = counters.setdefault(num_id, [0] * 9)
    current[level] += 1
    for idx in range(level + 1, len(current)):
        current[idx] = 0

    pattern = numbering.get("numbering_text_pattern")
    num_format = numbering.get("numbering_format")
    if pattern:
        display = pattern
        for idx in range(9):
            counter = current[idx]
            if counter:
                display = display.replace(f"%{idx + 1}", format_counter(counter, num_format))
        numbering["display_number"] = display
    else:
        numbering["display_number"] = format_counter(current[level], num_format)
    return numbering


def split_citation_token(token: str) -> list[tuple[str, str]]:
    inner = token.strip("（）()")
    parts = re.split(r"[；;]", inner)
    pairs = []
    for part in parts:
        years = re.findall(r"(?:19|20)\d{2}", part)
        if not years:
            continue
        author = re.split(r"[，,]?\s*(?:19|20)\d{2}", part, maxsplit=1)[0].strip()
        author = re.sub(r"(等|et al\.)$", "", author, flags=re.IGNORECASE).strip()
        if author:
            for year in years:
                pairs.append((author, year))
    return pairs


def reference_author_year(text: str) -> tuple[str, str] | None:
    match = re.search(r"(?:19|20)\d{2}", text)
    if not match:
        return None
    author = text[: match.start()].strip(" ，,。.")
    author = re.split(r"[、，,;&和]", author)[0].strip()
    if not author:
        return None
    return author, match.group(0)


def reference_language(text: str) -> str:
    leading = text.strip()[:40]
    if JAPANESE_CHAR_PATTERN.search(leading):
        return "japanese"
    if LATIN_LEADING_PATTERN.search(leading):
        return "western"
    if CHINESE_CHAR_PATTERN.search(leading):
        return "chinese"
    return "unknown"


def author_sort_key(author: str) -> str | None:
    author = author.strip()
    if not author:
        return None
    first = author[0]
    if first in COMMON_SURNAME_PINYIN:
        return COMMON_SURNAME_PINYIN[first] + author
    for initial, chars in PINYIN_INITIALS.items():
        if first in chars:
            return initial + author
    return None


def audit_chinese_author_order(reference_candidates: list[dict[str, Any]]) -> dict[str, Any]:
    chinese_refs = []
    unknown_authors = []
    for ref in reference_candidates:
        if reference_language(ref["text"]) != "chinese":
            continue
        pair = reference_author_year(ref["text"])
        if not pair:
            continue
        author, _year = pair
        key = author_sort_key(author)
        item = {"index": ref["index"], "author": author, "sort_key": key, "text": ref["text"]}
        chinese_refs.append(item)
        if key is None:
            unknown_authors.append(item)

    known_refs = [item for item in chinese_refs if item["sort_key"] is not None]
    sorted_known = sorted(known_refs, key=lambda item: item["sort_key"])
    out_of_order = []
    for current, expected in zip(known_refs, sorted_known):
        if current["index"] != expected["index"]:
            out_of_order.append(
                {
                    "current_index": current["index"],
                    "current_author": current["author"],
                    "expected_author_here": expected["author"],
                    "expected_index": expected["index"],
                }
            )

    return {
        "checked_count": len(known_refs),
        "unknown_count": len(unknown_authors),
        "unknown_authors": unknown_authors[:20],
        "is_likely_sorted": not out_of_order,
        "out_of_order": out_of_order[:20],
        "note": "Approximate check based on common surname pinyin initials; manually verify uncommon surnames and full pinyin order.",
    }


def audit_references(reference_candidates: list[dict[str, Any]], citation_samples: list[str]) -> dict[str, Any]:
    warnings = []
    grouped_by_entry: list[dict[str, Any]] = []
    languages = []
    reference_pairs = set()

    for ref in reference_candidates:
        text = ref["text"]
        index = ref["index"]
        lang = reference_language(text)
        languages.append(lang)
        pair = reference_author_year(text)
        if pair:
            reference_pairs.add(pair)

        entry_warnings = []
        if lang == "chinese":
            if re.search(r"[\u4e00-\u9fff],\s*[\u4e00-\u9fff]", text) or re.search(
                r"[\u4e00-\u9fff],\s*(?:19|20)\d{2}\.", text
            ):
                entry_warnings.append(
                    {
                        "index": index,
                        "type": "chinese_half_width_punctuation",
                        "message": "中文参考文献疑似使用半角逗号或英文句点。",
                        "text": text,
                    }
                )
            if REF_TAG_PATTERN.search(text):
                entry_warnings.append(
                    {
                        "index": index,
                        "type": "gbt_reference_tag",
                        "message": "参考文献含 [J]、[M]、[J/OL] 等标识，不符合《社会学研究》格式。",
                        "text": text,
                    }
                )
            if "《" not in text or "》" not in text:
                entry_warnings.append(
                    {
                        "index": index,
                        "type": "missing_chinese_title_marks",
                        "message": "中文参考文献疑似缺少文章名、书名或期刊名书名号《》。",
                        "text": text,
                    }
                )
        warnings.extend(entry_warnings)
        if entry_warnings:
            grouped_by_entry.append(
                {
                    "index": index,
                    "text": text,
                    "warning_types": [warning["type"] for warning in entry_warnings],
                    "messages": [warning["message"] for warning in entry_warnings],
                }
            )

    expected_order = {"chinese": 0, "japanese": 1, "western": 2, "unknown": 3}
    order_values = [expected_order.get(lang, 3) for lang in languages]
    if order_values != sorted(order_values):
        warnings.append(
            {
                "index": None,
                "type": "suspicious_language_order",
                "message": "参考文献疑似未按中文、日文、西文顺序排列。",
                "text": " -> ".join(languages),
            }
        )

    chinese_author_order = audit_chinese_author_order(reference_candidates)
    if not chinese_author_order["is_likely_sorted"]:
        warnings.append(
            {
                "index": None,
                "type": "suspicious_chinese_author_order",
                "message": "中文参考文献疑似未按作者姓氏拼音顺序排列。",
                "text": json.dumps(chinese_author_order["out_of_order"], ensure_ascii=False),
            }
        )

    citation_pairs = set()
    for sample in citation_samples:
        citation_pairs.update(split_citation_token(sample))

    orphan_citations = [
        {"author": author, "year": year}
        for author, year in sorted(citation_pairs)
        if (author, year) not in reference_pairs
    ]
    for orphan in orphan_citations[:50]:
        warnings.append(
            {
                "index": None,
                "type": "citation_without_reference",
                "message": "文内引用疑似无对应参考文献条目。",
                "text": f"{orphan['author']}，{orphan['year']}",
            }
        )

    return {
        "reference_count": len(reference_candidates),
        "language_sequence": languages,
        "warnings": warnings,
        "grouped_by_entry": grouped_by_entry,
        "chinese_author_order": chinese_author_order,
        "orphan_citations": orphan_citations[:50],
    }


def heading_level(item: dict[str, Any]) -> int:
    style = item.get("style")
    style_name = item.get("style_name") or ""
    if style in {"1", "2", "3", "4", "5", "6"}:
        return max(int(style) - 1, 1)
    match = re.search(r"([1-9])", style_name)
    if match and STYLE_HEADING_NAME_PATTERN.match(style_name):
        return int(match.group(1))
    pattern = item.get("numbering_text_pattern") or ""
    if pattern == "%1、":
        return 1
    if pattern == "（%1）":
        return 2
    if pattern == "%1.":
        return 3
    return 1


def build_heading_outline(heading_candidates: list[dict[str, Any]]) -> list[dict[str, Any]]:
    roots: list[dict[str, Any]] = []
    stack: list[dict[str, Any]] = []
    for heading in heading_candidates:
        level = heading_level(heading)
        node = {
            "index": heading["index"],
            "level": level,
            "display_text": heading.get("display_text", heading["text"]),
            "style": heading.get("style"),
            "style_name": heading.get("style_name"),
            "children": [],
        }
        while stack and stack[-1]["level"] >= level:
            stack.pop()
        if stack:
            stack[-1]["children"].append(node)
        else:
            roots.append(node)
        stack.append(node)
    return roots


def extract_docx(path: Path) -> dict[str, Any]:
    with zipfile.ZipFile(path) as zf:
        document = read_xml(zf, "word/document.xml")
        if document is None:
            raise ValueError("word/document.xml not found")
        numbering_map = read_numbering_map(zf)
        style_numbering_map = read_style_numbering_map(zf)
        style_name_map = read_style_name_map(zf)
        numbering_counters: dict[str, list[int]] = {}

        body = document.find("w:body", NS)
        paragraphs = []
        if body is not None:
            for index, p in enumerate(body.findall(".//w:p", NS), start=1):
                text = text_of(p)
                if not text:
                    continue
                style = para_style(p)
                numbering = paragraph_numbering(p, numbering_map, style_numbering_map, style)
                numbering = apply_numbering_display(numbering, numbering_counters)
                item = {
                    "index": index,
                    "text": text,
                    "display_text": f"{numbering['display_number']} {text}".strip()
                    if numbering.get("display_number")
                    else text,
                    "style": style,
                    "style_name": style_name_map.get(style) if style else None,
                    "alignment": para_align(p),
                }
                item.update(first_run_fonts(p))
                item.update(dominant_run_format(p))
                item.update(numbering)
                item["is_heading_candidate"] = is_heading_candidate(item)
                paragraphs.append(item)

        tables = document.findall(".//w:tbl", NS)
        headers = [
            text_of(h)
            for name in zf.namelist()
            if name.startswith("word/header") and name.endswith(".xml")
            for h in (read_xml(zf, name),)
            if h is not None
        ]
        footers = [
            text_of(f)
            for name in zf.namelist()
            if name.startswith("word/footer") and name.endswith(".xml")
            for f in (read_xml(zf, name),)
            if f is not None
        ]
        footnotes_root = read_xml(zf, "word/footnotes.xml")
        footnotes = []
        if footnotes_root is not None:
            for footnote in footnotes_root.findall(".//w:footnote", NS):
                note_text = text_of(footnote)
                if note_text:
                    footnotes.append(note_text)

    plain_text = "\n".join(p["text"] for p in paragraphs)
    heading_candidates = [p for p in paragraphs if p["is_heading_candidate"]]
    heading_outline = build_heading_outline(heading_candidates)
    numbered_paragraph_candidates = [p for p in paragraphs if p.get("num_id")]
    citation_samples = sorted(set(CITATION_PATTERN.findall(plain_text)))[:50]

    reference_start = None
    for p in paragraphs:
        if p["text"] in {"参考文献", "References", "文献"} or p["text"].startswith("参考文献"):
            reference_start = p["index"]
            break

    reference_candidates = []
    if reference_start is not None:
        reference_candidates = [
            {"index": p["index"], "text": p["text"]}
            for p in paragraphs
            if p["index"] > reference_start and REF_YEAR_PATTERN.search(p["text"])
        ][:80]

    caption_candidates = []
    for p in paragraphs:
        text = p["text"]
        is_short_caption = (
            len(text) <= 80
            and re.match(r"^\s*(图|表)\s*\d+\s*[^\d\s.%％].*", text)
            and not re.match(r"^\s*表\s*\d+中", text)
        )
        if is_short_caption or text.startswith(("资料来源", "注：", "说明：")):
            caption_candidates.append({"index": p["index"], "text": text})

    abstract_positions = [
        {"index": p["index"], "text": p["text"][:120]}
        for p in paragraphs
        if p["text"].startswith(("提要：", "摘要：", "关键词：", "关键字："))
    ]

    possible_half_width_punctuation = [
        {"index": p["index"], "text": p["text"][:160]}
        for p in paragraphs
        if re.search(r"[\u4e00-\u9fff][,;:?!][\u4e00-\u9fff]", p["text"])
    ][:50]
    reference_audit = audit_references(reference_candidates, citation_samples)

    return {
        "file": str(path),
        "paragraph_count": len(paragraphs),
        "table_count": len(tables),
        "header_count": len(headers),
        "footer_count": len(footers),
        "footnote_count": len(footnotes),
        "title_candidates": paragraphs[:5],
        "abstract_keyword_positions": abstract_positions,
        "heading_candidates": heading_candidates[:80],
        "heading_outline": heading_outline,
        "numbered_paragraph_candidates": numbered_paragraph_candidates[:120],
        "caption_candidates": caption_candidates[:80],
        "citation_samples": citation_samples,
        "reference_section_start_index": reference_start,
        "reference_candidates": reference_candidates,
        "reference_audit": reference_audit,
        "possible_half_width_punctuation": possible_half_width_punctuation,
        "headers": headers,
        "footers": footers,
        "footnote_samples": footnotes[:20],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Read-only DOCX style audit")
    parser.add_argument("docx", help="Path to a .docx manuscript")
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON")
    parser.add_argument("--output", help="Optional path to save the JSON audit")
    args = parser.parse_args()

    path = Path(args.docx)
    if not path.exists():
        print(f"File not found: {path}", file=sys.stderr)
        return 2
    if path.suffix.lower() != ".docx":
        print("Input must be a .docx file", file=sys.stderr)
        return 2

    try:
        result = extract_docx(path)
    except Exception as exc:  # noqa: BLE001 - CLI should return readable errors.
        print(f"Failed to audit DOCX: {exc}", file=sys.stderr)
        return 1

    indent = 2 if args.pretty else None
    output = json.dumps(result, ensure_ascii=False, indent=indent)
    if args.output:
        Path(args.output).write_text(output, encoding="utf-8")
    print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
