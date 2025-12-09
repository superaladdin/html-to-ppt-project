from bs4 import BeautifulSoup
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

# ============================
#  Paste your HTML here
# ============================
html_content = """

<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>南通家纺全球化品牌战略中的艺术营销升级方案</title>
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/reveal.js@4.5.0/dist/reset.css">
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/reveal.js@4.5.0/dist/reveal.css">
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/reveal.js@4.5.0/dist/theme/white.css">
    <style>
        .reveal h1 { font-size: 1.8em; color: #1a365d; margin-bottom: 0.5em; }
        .reveal h2 { font-size: 1.4em; color: #2c5282; }
        .reveal ul { text-align: left; font-size: 0.85em; }
        .reveal li { margin-bottom: 0.4em; line-height: 1.4; }
        .reveal .highlight { color: #c53030; font-weight: bold; }
        .reveal .subtitle { font-size: 0.9em; color: #4a5568; margin-top: 0.3em; }
        .reveal section { padding: 20px; }
    </style>
</head>
<body>
    <div class="reveal">
        <div class="slides">
            
            <!-- 第1页：封面 -->
            <section>
                <h1>南通家纺全球化品牌战略中的艺术营销升级方案</h1>
                <p class="subtitle">以艺术赋能品牌，以文化驱动全球化</p>
                <br>
                <p style="font-size: 0.7em; color: #718096;">
                    核心观点：通过艺术营销升级，将南通家纺从"制造出口"转型为"品牌出海"，<br>
                    实现品牌溢价提升30%，全球市场份额增长15%
                </p>
            </section>

            <!-- 第2页：核心结论 -->
            <section>
                <h1>核心结论：艺术营销是南通家纺全球化品牌突围的关键杠杆</h1>
                <ul>
                    <li><span class="highlight">战略必要性：</span>全球家纺市场竞争升级，单纯价格优势难以持续，品牌价值成为核心竞争力</li>
                    <li><span class="highlight">差异化路径：</span>艺术营销能够有效传递南通家纺的工艺美学与文化底蕴，构建独特品牌认知</li>
                    <li><span class="highlight">商业价值：</span>艺术联名产品溢价可达40-60%，艺术化品牌形象提升消费者支付意愿25%以上</li>
                    <li><span class="highlight">实施可行性：</span>南通拥有深厚的纺织文化积淀与产业集群优势，具备艺术营销升级的资源基础</li>
                </ul>
            </section>

            <!-- 第3页：市场背景分析 -->
            <section>
                <h1>论据一：全球家纺市场格局变化倒逼品牌升级</h1>
                <ul>
                    <li><span class="highlight">市场规模：</span>全球家纺市场规模超1500亿美元，年均增长率4.5%，高端市场增速达7.2%</li>
                    <li><span class="highlight">竞争态势：</span>欧美品牌占据高端市场70%份额，亚洲品牌主要集中在中低端，利润空间受挤压</li>
                    <li><span class="highlight">消费趋势：</span>Z世代与千禧一代消费者更注重产品的艺术性、故事性与可持续性</li>
                    <li><span class="highlight">渠道变革：</span>DTC模式兴起，品牌可直接触达全球消费者，为中国家纺品牌出海提供新机遇</li>
                    <li><span class="highlight">南通现状：</span>年产值超2000亿元，出口额占全国30%，但自主品牌出口占比不足15%</li>
                </ul>
            </section>

            <!-- 第4页：艺术营销价值论证 -->
            <section>
                <h1>论据二：艺术营销已被验证为家纺品牌升级的有效路径</h1>
                <ul>
                    <li><span class="highlight">爱马仕案例：</span>将丝巾定位为"可穿戴的艺术品"，单品溢价达普通产品10倍，艺术家联名系列供不应求</li>
                    <li><span class="highlight">宜家策略：</span>持续与艺术家合作推出限量系列，提升品牌调性同时带动整体销售增长12%</li>
                    <li><span class="highlight">日本今治毛巾：</span>通过工艺美学叙事与设计师联名，从区域品牌升级为全球高端毛巾代名词</li>
                    <li><span class="highlight">消费者洞察：</span>73%的高端家纺消费者愿意为"具有艺术价值"的产品支付更高价格</li>
                    <li><span class="highlight">数据验证：</span>艺术营销投资回报率（ROI）较传统广告高出2.3倍，品牌记忆度提升45%</li>
                </ul>
            </section>

            <!-- 第5页：南通优势分析 -->
            <section>
                <h1>论据三：南通家纺具备艺术营销升级的独特资源禀赋</h1>
                <ul>
                    <li><span class="highlight">历史底蕴：</span>南通纺织历史逾百年，张謇创办大生纱厂开中国近代民族工业先河，文化故事丰富</li>
                    <li><span class="highlight">工艺传承：</span>蓝印花布、扎染等非遗技艺，刺绣、提花等精湛工艺，具备艺术化呈现的天然素材</li>
                    <li><span class="highlight">产业集群：</span>5000+家纺企业，完整产业链支撑快速响应与定制化生产能力</li>
                    <li><span class="highlight">设计资源：</span>多所纺织院校与设计机构集聚，年培养设计人才3000+，可对接国际设计资源</li>
                    <li><span class="highlight">政策支持：</span>地方政府"品牌强市"战略，设立品牌建设专项基金，支持企业全球化布局</li>
                </ul>
            </section>

            <!-- 第6页：战略框架 -->
            <section>
                <h1>方案一：构建"四维一体"艺术营销战略框架</h1>
                <ul>
                    <li><span class="highlight">产品艺术化：</span>建立艺术家驻地计划，开发大师联名系列、非遗工艺限量款、可持续艺术系列三大产品线</li>
                    <li><span class="highlight">内容故事化：</span>打造"南通织造"品牌IP，通过纪录片、艺术展、社交媒体讲述工艺美学与匠人故事</li>
                    <li><span class="highlight">体验场景化：</span>建设家纺艺术博物馆，开设全球旗舰体验店，打造沉浸式品牌体验空间</li>
                    <li><span class="highlight">传播全球化：</span>参与国际设计周与艺博会，建立全球KOL艺术家合作网络，本地化内容运营</li>
                </ul>
            </section>

            <!-- 第7页：产品策略 -->
            <section>
                <h1>方案二：产品艺术化升级的三大实施路径</h1>
                <ul>
                    <li><span class="highlight">艺术家联名计划：</span>每年邀请3-5位国际艺术家进行创作合作，推出限量艺术家系列，定价提升50-100%</li>
                    <li><span class="highlight">非遗活化项目：</span>将蓝印花布、刺绣等传统工艺与现代设计融合，打造"新东方美学"产品线</li>
                    <li><span class="highlight">可持续艺术系列：</span>采用环保材料与工艺，融入艺术设计，满足欧美市场可持续消费需求</li>
                    <li><span class="highlight">定制化服务：</span>提供艺术家定制、图案定制等高端服务，服务溢价率可达200%以上</li>
                    <li><span class="highlight">产品分层策略：</span>基础款保持性价比优势，艺术款承担品牌形象提升功能，形成产品金字塔</li>
                </ul>
            </section>

            <!-- 第8页：传播策略 -->
            <section>
                <h1>方案三：全球化艺术传播的立体化布局</h1>
                <ul>
                    <li><span class="highlight">国际展会策略：</span>参加米兰设计周、巴黎家居展、法兰克福家纺展，建立高端品牌形象触点</li>
                    <li><span class="highlight">艺术跨界合作：</span>与国际博物馆、画廊合作推出联名产品，借势艺术机构品牌背书</li>
                    <li><span class="highlight">数字内容矩阵：</span>YouTube工艺纪录片、Instagram艺术视觉、Pinterest家居灵感，分平台精细化运营</li>
                    <li><span class="highlight">KOL合作网络：</span>建立设计师、艺术家、生活方式博主三类KOL合作体系，覆盖目标市场</li>
                    <li><span class="highlight">本地化运营：</span>欧洲强调工艺与可持续，北美突出设计与个性，日韩聚焦品质与细节</li>
                </ul>
            </section>

            <!-- 第9页：实施路径 -->
            <section>
                <h1>实施路径：分阶段推进，三年实现品牌跃升</h1>
                <ul>
                    <li><span class="highlight">第一阶段（1-12个月）：</span>完成品牌艺术定位，建立首批艺术家合作，推出3个试点产品系列，参加2个国际展会</li>
                    <li><span class="highlight">第二阶段（13-24个月）：</span>建设品牌体验中心，扩大艺术家合作网络至15人，进入5个重点海外市场，DTC渠道上线</li>
                    <li><span class="highlight">第三阶段（25-36个月）：</span>开设3家海外旗舰店，艺术产品线贡献营收占比达25%，品牌知名度进入目标市场TOP10</li>
                    <li><span class="highlight">投资预算：</span>三年总投资约5000万元，预计第三年实现品牌溢价带来的增量利润覆盖投资</li>
                    <li><span class="highlight">关键里程碑：</span>每阶段设置3-5个可量化的KPI，季度复盘调整策略</li>
                </ul>
            </section>

            <!-- 第10页：总结与行动建议 -->
            <section>
                <h1>总结：立即启动艺术营销升级，抢占全球化品牌高地</h1>
                <ul>
                    <li><span class="highlight">战略定位：</span>将"艺术营销"作为南通家纺全球化品牌战略的核心驱动力，差异化竞争的关键抓手</li>
                    <li><span class="highlight">组织保障：</span>成立品牌艺术中心，引进国际化品牌与创意人才，建立艺术家资源库</li>
                    <li><span class="highlight">资源整合：</span>政府、协会、龙头企业联动，设立艺术营销专项基金，降低单一企业试错成本</li>
                    <li><span class="highlight">立即行动：</span>筛选3-5家标杆企业先行试点，6个月内推出首批艺术联名产品，验证模式后规模化推广</li>
                    <li><span class="highlight">预期成效：</span>三年内实现品牌溢价提升30%，自主品牌出口占比提升至25%，全球市场份额增长15%</li>
                </ul>
            </section>

        </div>
    </div>

    <script src="https://cdn.jsdelivr.net/npm/reveal.js@4.5.0/dist/reveal.js"></script>
    <script>
        Reveal.initialize({
            hash: true,
            slideNumber: true,
            transition: 'slide',
            width: 1200,
            height: 700,
            margin: 0.1
        });
    </script>
</body>
</html>

TITLE_FONT = "Arial"
BODY_FONT = "Arial"
TITLE_SIZE = 40
BODY_SIZE = 22

prs = Presentation()

def add_slide(title, bullets):
    slide_layout = prs.slide_layouts[1]  # Title + Content
    slide = prs.slides.add_slide(slide_layout)

    title_box = slide.shapes.title
    content_box = slide.shapes.placeholders[1]

    title_box.text = title
    title_tf = title_box.text_frame
    title_tf.paragraphs[0].font.size = Pt(TITLE_SIZE)
    title_tf.paragraphs[0].font.name = TITLE_FONT

    tf = content_box.text_frame
    tf.clear()

    for b in bullets:
        p = tf.add_paragraph()
        p.text = b
        p.level = 0
        p.font.size = Pt(BODY_SIZE)
        p.font.name = BODY_FONT
        p.alignment = PP_ALIGN.LEFT

soup = BeautifulSoup(html_content, "html.parser")
slides = soup.find_all("section")

for s in slides:
    title_tag = s.find(["h1", "h2", "h3"])
    title = title_tag.get_text(strip=True) if title_tag else "Untitled Slide"
    bullets = [li.get_text(strip=True) for li in s.find_all("li")]
    add_slide(title, bullets)

output_file = "output.pptx"
prs.save(output_file)
print(f"PPT 已成功生成: {output_file}")

