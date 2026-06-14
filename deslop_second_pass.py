from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
import tempfile
import xml.etree.ElementTree as ET


DOCX = Path("刷出来的二语能力_数字生活中的二语习得_书稿_平台扩展脚注版.docx")
BACKUP = Path("刷出来的二语能力_数字生活中的二语习得_书稿_平台扩展脚注版_第二轮前备份.docx")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
ET.register_namespace("w", W_NS)


def wt(name: str) -> str:
    return f"{{{W_NS}}}{name}"


REPLACEMENTS: dict[int, str] = {
    23: "本书不把问题停在“手机能不能提高外语成绩”这种粗浅判断上。更值得追问的是，数字生活给学习者带来了怎样的输入、互动和反馈，这些材料怎样被注意、加工和使用，学习者又会在哪些地方误以为自己已经学会。二语习得理论能帮助我们拆开这些日常现象。Krashen 的输入假说提醒我们，听见和看见语言只是起点；Schmidt 的注意假说说明，没有被学习者注意到的形式很难进入发展轨道；Long 的互动假说和 Swain 的输出假说则把问题推到对话中，学习者要在表达受阻时调整自己的语言。",
    41: "同一个数字场景可以支持不同层次的学习。看一条旅游视频时，有人先抓地点名词和方向表达，有人会注意博主怎样铺垫观点；水平更高的学习者还可能观察评论区里的赞同、反讽和补充。可供性并不是材料本身固定带来的，它是在学习者与材料互动时被发现和使用的。",
    46: "平台设计也会影响可供性。短视频平台不断鼓励继续滑动，学习者很容易在“下一条”里丢掉刚刚遇到的新表达；词典软件方便查词，却未必提醒他复用；社交平台偏向快速反应，也不鼓励慢慢修改。学习者要意识到，平台通常更关心停留时长，而不是语言习得。",
    50: "对二语学习者来说，材料来源改变以后，学习者角色也跟着变了。他不再只是回答问题的人，也可能发问、评价、求助或组织讨论。Norton 的投资理论可以解释这种变化。学习者愿不愿意开口，往往取决于他能否在某个社群里获得位置。一个外国学生在中文游戏群里学会“集合”“别单走”“我没技能了”，不是因为这些词出现在词表里，而是因为这些表达能让他被队友当作可协作的人。",
    54: "真实任务当然不能完全替代课堂。数字生活给学习者机会，课堂则提供慢下来的空间。学习者在真实场景里先暴露问题，再回到课堂或笔记中整理规律，这样更符合二语发展过程。较好的学习设计，是让生活提供任务，课堂帮助反思，下一次生活任务再检验反思是否有效。",
    56: "一种可行设计是“模拟后真实”。学习者可以先在课堂里模拟点餐、问路或评论，再进入真实页面完成同类任务。模拟阶段降低风险，真实阶段检验语言。这样，学习者不用被直接丢进真实生活里硬撑，也不会一直停留在纸上谈兵的阶段。",
    63: "可理解并不等于轻松。输入太顺滑时，学习者可能只是在消费内容。有效的 i+1 往往会留下一点需要回看的地方。与其连续刷完十条，不如挑出一条内容，暂停两三次，记下自己本来没听出来、后来通过字幕确认的表达。短视频的学习价值，往往藏在这些小停顿里。",
    64: "“一点压力”不是让学习者痛苦，而是让他必须调动已有知识。看中文短视频时，学习者如果完全依靠画面猜意思，语言可能没有被真正处理；每一句都暂停查词，理解又会被打断。比较合适的材料通常有清楚情境，也有少量陌生表达。一个留学生看“宿舍改造”视频，能通过画面理解买东西、收纳、布置，同时遇到“性价比”“踩坑”“平替”这类新词。",
    74: "注意假说可以转化成一个很具体的字幕使用方法。学习者可以先只看画面听声音，写下大意；随后开字幕，圈出自己没听出来的词；如果还有余力，再跟读其中两三句，最后关字幕复听。这样，字幕就不再只是拐杖，而成了校对工具。学习者把差距找出来，才有机会调整自己的听辨系统。",
    84: "词块还能推动输出。学习者看完视频后，不必只背“踩雷”这个词，可以把它放进自己的经历里写几句话，说明自己为什么不推荐，或者换成更正式的表达。这个过程把词块放进新语境，逼迫学习者调整句法和搭配。Swain 所说的输出推动作用，正是在这种改写中出现。",
    85: "词块还可以帮助学习者形成语篇组织。短视频博主常有固定结构，可能先制造悬念，也可能从评价或反差切入，随后展示过程，最后给出态度。学习者可以抽取“先说结论”“没想到的是”“最关键的一点”这类结构性表达。它们不只是词汇，也帮助学习者把一段话组织起来。",
    95: "学习者可以从“半参与”开始。先不急着发长评论，而是观察同一个视频下的高赞评论，看别人怎样赞同、补充、反讽或接梗。随后模仿其中一种功能写一句自己的评论。模仿不是抄袭，而是学习社群里的话语动作。很多二语表达问题并不在语法，而在于学习者不知道该用什么动作进入话题。",
    102: "弹幕会帮助学习者理解，也会把学习者带进网络语体。网络语体不是错误语言，它有自己的节奏和边界。问题在于，学习者如果只从弹幕学表达，可能把强情绪、缩写和玩笑话带到不合适的场合。语用能力要求学习者判断谁在说、对谁说、在哪个关系里说。弹幕提供了观察材料，也要求学习者保持距离。",
    107: "学习者也可以尝试写弹幕，但目标不宜一开始就设得太高。先写简单的情绪反应，如“好好笑”“有点难过”；熟悉以后再补充信息，或者回应前面的弹幕。任务难度一点点增加，输出压力也随之上来。社会文化理论中的支架，在这里表现为这种渐进的任务分层。",
    128: "学习者可以把外卖任务拆开看。刚开始只要识别菜名和口味，随后学习写备注和询问，遇到漏送、迟到、退款时再练习说明问题。每一层都对应不同语言功能。这样的拆分比简单教“餐馆用语”更贴近数字生活。",
    162: "比较可行的路径是从低风险空间开始。学习者可以在小群里发语音，之后再去公开评论；也可以先复述别人的句式，等表达稳定后再加入自己的观点。熟悉的人先给纠错，陌生反馈可以放到后面。投资不是一次性决定，而是在安全感和回报之间慢慢调整。",
    197: "这并不是说学习者不该用工具。真实生活里，翻译工具可以帮助人完成重要沟通，尤其是在医疗、法律、紧急事务中。学习问题出在所有表达都交给工具。比较合适的训练顺序，是先保留自己的粗糙版本，再让工具改写，接着比较差异并重写。学习者要保留第一稿，因为第一稿暴露了真正的中介语状态。",
    211: "过度害怕语体错误也会让学习者不敢使用真实语言。比较稳妥的态度是先理解，再小范围试用，最后根据反馈调整。学习者可以在熟悉朋友面前试一个新表达，问一句“这样说自然吗”。这种元语言提问本身就是很有价值的互动，它让学习者把语用判断变成可讨论的问题。",
    218: "以“用中文点外卖”为例，任务目标不是背菜名，而是完成一次真实点餐。学习者先浏览几家店，记录常见口味和备注表达；之后模仿评论写出自己的需求，请同伴或老师指出不自然的地方；真正下单以后，再保存成功表达。这个任务不长，却包含输入、输出和反馈。",
    221: "循环还需要难度递进。学习者可以从看懂外卖备注开始，慢慢过渡到写自己的备注，再到和店家沟通特殊需求。每一步都比上一步多一点输出或互动。动态评估强调支架与发展区的关系，学习者需要的不是突然挑战高难度，而是在可承受范围内不断撤掉支架。",
    230: "结果页可以加入“证据条”。系统判断学习者为高输入低输出型时，不只给标签，还列出依据，可能是观看频率高、复述频率低、真实互动少。后面的行动建议也可以写得小一点，例如先选一条视频复述，再写一条评论，最后请同伴修改一句最不自然的表达。形成性评价的重点，是把诊断变成行动。",
    251: "弹幕学习可以被设计成一个小任务。学习者先不打开弹幕，写下自己理解的主要内容；随后打开弹幕，标记弹幕集中出现的位置；最后回到原视频，解释这些位置为什么引发反应。这个任务把弹幕从娱乐信息变成理解证据。学习者不需要逐条读懂所有弹幕，而是学会利用集体反应定位语言和文化难点。",
    265: "参与路径可以被设计得更细。学习者可以先写反应型评论，如“讲得很清楚”；熟悉以后再写补充型评论，比如“这里还可以加一个例子”；再往后才进入讨论型评论，尝试从另一个角度提出看法。不同评论对语言要求不同，也对应不同社群位置。学习者从简单回应开始，并不是水平低，而是在用合理方式进入社群。",
    272: "任务型语言教学强调，语言学习应围绕有意义的目标展开。小红书攻略天然带有任务结构。标题先把读者拉进来，如“上海三小时citywalk路线”“新手来中国点奶茶不踩雷”；正文给出步骤和评价，评论区继续补充细节。学习者读这样的内容，学到的不只是词汇，还有汉语中怎样给建议、表达经验、提醒风险和建立可信度。",
    289: "“种草”和“避雷”背后其实是立场表达。作者并不是中立地描述商品或地点，而是在邀请读者接受某种判断。学习者要学会区分事实句和评价句。“步行十分钟到地铁站”提供信息，“位置真的很方便”给出态度；“套餐包含饮料”是事实，“性价比很高”则是判断。能分清这两类句子，学习者才更容易写出清楚的中文评价。",
    296: "因此，自测结果应该像一面镜子，而不是像一张判决书。一个学习者被判断为“高输入低输出型”，并不是说他能力差，而是说明他的学习链条里缺少输出和反馈。另一个学习者属于“互动成长型”，也不代表没有问题，他可能很敢说，却经常把网络语体带进正式表达。形成性评价{FN1}的价值就在于把结果转化成下一步行动。",
    308: "网页的第一屏可以只保留核心主题，让读者知道这是一本关于数字生活和二语习得的书；真正的内容通过点击进入。这样符合用户之前的设想，也更像电子作品。首页不需要解释所有章节，只要提供清楚入口。场景地图、案例馆、自测系统和资源区在进入后再展开，读者也更容易按自己的问题寻找材料。",
    311: "资源区可以做得更像“工具架”。每个资源不只给名称，还要写清用途，说明它适合练输入、输出、反馈还是记录。语言学习 App 适合稳定输入，社交平台适合真实互动，语音转写工具能帮助检查发音和复述，笔记模板则适合反思。分类清楚，读者才知道为什么点它。",
    320: "未来还会出现一个更难的问题，学习者的作品到底有多少是自己的能力。AI 可以润色句子，字幕可以实时翻译，浏览器可以自动解释网页。传统考试常通过禁止工具来保持边界，但真实生活不会禁止工具。二语教育需要同时讨论独立完成语言任务的能力，以及合理借助工具完成任务的能力。",
}


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
ET.register_namespace("w", W_NS)


def wt(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def preserve_space(text_el: ET.Element, text: str) -> None:
    if text.startswith(" ") or text.endswith(" "):
        text_el.set(f"{{{XML_NS}}}space", "preserve")


def first_run_properties(paragraph: ET.Element) -> ET.Element | None:
    for run in paragraph.findall(wt("r")):
        r_pr = run.find(wt("rPr"))
        if r_pr is not None:
            return deepcopy(r_pr)
    return None


def text_run(text: str, r_pr: ET.Element | None) -> ET.Element:
    run = ET.Element(wt("r"))
    if r_pr is not None:
        run.append(deepcopy(r_pr))
    text_el = ET.SubElement(run, wt("t"))
    preserve_space(text_el, text)
    text_el.text = text
    return run


def footnote_runs(paragraph: ET.Element) -> list[ET.Element]:
    return [
        deepcopy(run)
        for run in paragraph.findall(wt("r"))
        if run.find(wt("footnoteReference")) is not None
    ]


def replace_paragraph(paragraph: ET.Element, text: str) -> None:
    refs = footnote_runs(paragraph)
    r_pr = first_run_properties(paragraph)
    p_pr = paragraph.find(wt("pPr"))
    saved_p_pr = deepcopy(p_pr) if p_pr is not None else None

    for child in list(paragraph):
        paragraph.remove(child)
    if saved_p_pr is not None:
        paragraph.append(saved_p_pr)

    parts = text.split("{FN1}")
    paragraph.append(text_run(parts[0], r_pr))
    if len(parts) > 1:
        if refs:
            paragraph.append(refs[0])
        paragraph.append(text_run("{FN1}".join(parts[1:]), r_pr))
        for ref in refs[1:]:
            paragraph.append(ref)
    else:
        for ref in refs:
            paragraph.append(ref)


def clean_orphan_empty_footnotes(entries: dict[str, bytes]) -> None:
    if "word/footnotes.xml" not in entries:
        return
    doc_root = ET.fromstring(entries["word/document.xml"])
    used_ids = {
        ref.get(wt("id"))
        for ref in doc_root.findall(".//" + wt("footnoteReference"))
    }

    foot_root = ET.fromstring(entries["word/footnotes.xml"])
    for footnote in list(foot_root.findall(wt("footnote"))):
        footnote_id = footnote.get(wt("id"))
        text = "".join(t.text or "" for t in footnote.findall(".//" + wt("t"))).strip()
        if footnote_id not in used_ids and not text:
            foot_root.remove(footnote)

    entries["word/footnotes.xml"] = ET.tostring(
        foot_root, encoding="utf-8", xml_declaration=True
    )


def main() -> None:
    if not DOCX.exists():
        raise FileNotFoundError(DOCX)
    if not BACKUP.exists():
        BACKUP.write_bytes(DOCX.read_bytes())

    with ZipFile(DOCX, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    root = ET.fromstring(entries["word/document.xml"])
    paragraphs = root.findall(".//" + wt("p"))

    for idx, text in REPLACEMENTS.items():
        replace_paragraph(paragraphs[idx], text)

    entries["word/document.xml"] = ET.tostring(
        root, encoding="utf-8", xml_declaration=True
    )
    clean_orphan_empty_footnotes(entries)

    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx", dir=DOCX.parent) as tmp:
        tmp_path = Path(tmp.name)

    try:
        with ZipFile(tmp_path, "w", ZIP_DEFLATED) as zout:
            for name, data in entries.items():
                zout.writestr(name, data)
        tmp_path.replace(DOCX)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    print(DOCX.resolve())


if __name__ == "__main__":
    main()
