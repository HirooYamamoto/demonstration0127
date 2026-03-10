from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ページ余白設定
section = doc.sections[0]
section.top_margin = Cm(2.5)
section.bottom_margin = Cm(2.5)
section.left_margin = Cm(3.0)
section.right_margin = Cm(2.5)

# ===== スタイル定義 =====
styles = doc.styles

def set_font(run, name_ja='游明朝', name_en='Times New Roman', size=11, bold=False, color=None):
    run.font.name = name_en
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    r = run._r
    rPr = r.get_or_add_rPr()
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), name_ja)
    rPr.insert(0, rFonts)

def add_heading(doc, text, level=1, color=(0, 51, 102)):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18 if level == 1 else 12)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    size = {1: 16, 2: 13, 3: 11}[level]
    set_font(run, size=size, bold=True, color=color)
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '6')
        bottom.set(qn('w:space'), '4')
        bottom.set(qn('w:color'), '003366')
        pBdr.append(bottom)
        pPr.append(pBdr)
    return p

def add_body(doc, text, indent=0, space_after=6, italic=False, color=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if indent:
        p.paragraph_format.left_indent = Cm(indent)
    run = p.add_run(text)
    set_font(run, size=10.5, color=color)
    if italic:
        run.font.italic = True
    return p

def add_quote(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.5)
    p.paragraph_format.right_indent = Cm(1.5)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), '12')
    left.set(qn('w:space'), '8')
    left.set(qn('w:color'), '4472C4')
    pBdr.append(left)
    pPr.append(pBdr)
    run = p.add_run(text)
    set_font(run, name_ja='游明朝', size=10.5, color=(60, 60, 120))
    run.font.italic = True
    return p

def add_bullet(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(level * 0.8)
    p.paragraph_format.space_after = Pt(4)
    bullet = '● ' if level == 1 else '◆ '
    run = p.add_run(bullet + text)
    set_font(run, size=10.5)
    return p

def add_phase_box(doc, phase, title, items):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(f'{phase}：{title}')
    set_font(run, size=10.5, bold=True, color=(0, 112, 192))
    for item in items:
        sub = doc.add_paragraph()
        sub.paragraph_format.left_indent = Cm(1.5)
        sub.paragraph_format.space_after = Pt(2)
        r = sub.add_run('→ ' + item)
        set_font(r, size=10)

# ===== 表紙 =====
doc.add_paragraph()
doc.add_paragraph()

p_title = doc.add_paragraph()
p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_title.paragraph_format.space_after = Pt(8)
run = p_title.add_run('企画提案書')
set_font(run, name_ja='游ゴシック', size=13, color=(100, 100, 100))

p_main = doc.add_paragraph()
p_main.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_main.paragraph_format.space_after = Pt(12)
run = p_main.add_run('Great Attractor')
set_font(run, name_ja='游ゴシック', name_en='Garamond', size=28, bold=True, color=(0, 51, 102))

p_sub = doc.add_paragraph()
p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_sub.paragraph_format.space_after = Pt(40)
run = p_sub.add_run('── 未来の科学者への架け橋 ──')
set_font(run, size=14, color=(70, 130, 180))

doc.add_paragraph()

p_date = doc.add_paragraph()
p_date.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p_date.add_run('2026年3月')
set_font(run, size=11, color=(100, 100, 100))

doc.add_page_break()

# ===== 序文：童の問いかけ =====
add_heading(doc, '序文　——　童（わらべ）への問いかけ', level=1)

add_body(doc, '　ずっと小さかった子供の頃の夢、覚えていますか？')
add_body(doc, '　一度は「科学者になりたい」「ノーベル賞を取りたい」と言った方も、いるのではないでしょうか。')
add_body(doc, '　他愛ない子供の夢、と今は片付けていませんか？')

doc.add_paragraph()

add_body(doc, '　小学生だから、研究として出来ることは限られている。そう考える方も多いかもしれません。しかし私は、ここで一つの実例を挙げます。')

doc.add_paragraph()

# 丈くんの事例
add_heading(doc, '【実例】10歳の昆虫研究者　長井丈くん', level=2, color=(0, 112, 192))

add_body(doc, '　2024年8月、京都で開催されたICE（国際昆虫学会議）。この国際的な舞台で"大人の度肝を抜く研究"を発表したのは、神戸市に住む小学5年生・長井丈くん（当時10歳）でした。')

add_body(doc, '　丈くんが研究したテーマは「アゲハ蝶の幼虫期の記憶の遺伝」。幼虫にラベンダーの匂いを嗅がせながら電気ショックを与えて記憶を形成させ、その記憶が成虫になっても残り、さらに子・孫の世代へと遺伝するかを調べました。結果、68%の蝶がラベンダーを忌避し、その子孫も同様の反応を示しました。')

add_body(doc, '　この研究の原点は5歳の頃。庭のレモンの木に産み付けられたアゲハの蛹が羽化に失敗して死んでしまった「悔しさ」でした。小学1年生から観察を始め、5年間で1,000匹以上を記録。海外の大学教授に自ら手紙を送るという行動力も見せ、フロリダ大学・河原章人教授からも「すごい学者になると期待している」と太鼓判を押されています。')

add_quote(doc, '「蝶は神様です。僕を引きつけてくれて、5年間を巻き込みました。そう思わせてくれるアゲハに本当に感謝しています」\n── 長井丈くん（10歳）')

add_body(doc, '　10歳の子どもは、我々から見れば未熟な未成年かもしれません。しかし、立派な科学者の片鱗を見せている子達は少なくないのではないでしょうか。')

doc.add_paragraph()

# コリントの詩
add_heading(doc, '一編の詩', level=2, color=(80, 80, 120))

add_quote(doc, '童（わらべ）のときは\n語ることも童のごとく\n思うことも童のごとく\n論ずることも童のごとくなりしが\n人となりては童のことを捨てたり\n\n── 『コリントの信徒への手紙　一』')

add_body(doc, '　「捨てたり」——　しかし、ここにいる皆様に改めて投げかけたい。')

add_quote(doc, '皆様の中にいる童（わらべ）は、まだあなたの中にいる。その当時のままの眼差しで。')

add_body(doc, '　この企画の原動力は、まさに"童"のパートにあります。')

doc.add_page_break()

# ===== 企画概要 =====
add_heading(doc, '1．企画概要', level=1)

add_body(doc, '　本企画「Great Attractor」は、理科学機器を通じて子供たちの科学への好奇心を育て、未来の科学者への架け橋を築く、教育・ブランド戦略プログラムです。')

add_body(doc, '　これは単なる製品販促ではありません。理科教育という教育戦略の一部として位置付け、今の子供達が理科を愛する心を育て、志を立てるための壮大な取り組みです。')

doc.add_paragraph()

add_heading(doc, '社是との接続', level=2)

add_quote(doc, '「創造と開発」を基本とし常に世界最高の技術に挑戦し\n製品を通じて科学の進歩と社会の発展に貢献します')

add_body(doc, '　これまで「科学の進歩への貢献」は現在の科学者を対象としてきました。本企画は「未来の科学者を科学者にする」という、社是のより根源的な解釈の実践です。未来の科学者が科学に触れ、新しい発見をする瞬間に立ち会えるのは、まさに我々だからこそ可能な貢献です。')

doc.add_page_break()

# ===== ビジネス的意義 =====
add_heading(doc, '2．ビジネス的意義とCustomer Centricity', level=1)

add_heading(doc, '対極的な価値の両立', level=2)

add_body(doc, '　企業である以上、営業利益や第一線の科学者の研究への貢献を意識することは重要です。本企画が提示する価値は一見その対極に位置するように見えます。しかし未来の科学者の笑顔や達成感は、利益や論文数にはすぐに貢献しないものの、まさに我々にしかできない貢献です。')

add_heading(doc, '限りなく無限大の価値を持つ「顧客」', level=2)

add_body(doc, '　Customer Centricityの立場に立つならば、科学を楽しむ少年少女こそ、限りなく無限大の価値がある「顧客」です。')
add_bullet(doc, '今日の丈くんは、明日のノーベル賞科学者かもしれない')
add_bullet(doc, '幼少期に理科学機器に触れた体験は、生涯にわたる製品ロイヤルティを生む')
add_bullet(doc, '彼等の笑顔は月並みながら「プライスレス」——　数値化できない長期的資産')

doc.add_paragraph()

add_body(doc, '　ただし、我々もビジネスとして見る以上、自由奔放に継続し続けることは困難です。そこで重要なのが、持続可能な設計です。')

doc.add_page_break()

# ===== ラヴォワジェ型エバンジェリスト =====
add_heading(doc, '3．ラヴォワジェ型エバンジェリスト', level=1)

add_heading(doc, 'コンセプト', level=2)

add_body(doc, '　持続性の鍵として、理科教員を「伴走者」かつ「ベータユーザー」としてプロジェクトに組み込みます。この役割を"ラヴォワジェ型エバンジェリスト"と呼びます。')

add_quote(doc, 'アントワーヌ・ラヴォワジェ（1743-1794）\n近代化学の父。科学をこよなく愛し、\n自宅での実験研究を「聖なる時間」と呼んだ。')

add_body(doc, '　ラヴォワジェは単に科学を愛しただけでなく、実験を体系化し、記録し、再現可能にした人物です。エバンジェリストとしての教員に求める役割そのものを体現しています。')

add_heading(doc, '教員エバンジェリストの役割', level=2)

add_bullet(doc, '製品のベータユーザーとして実際の授業で活用')
add_bullet(doc, '長井丈くんのような実例を用いて子供達の好奇心を刺激')
add_bullet(doc, '「なぜ？の探求」の面白さを伝える仕掛けを共同設計')
add_bullet(doc, '成功事例を記録・共有し、他校への横展開を推進')

add_body(doc, '　これは教員を「販促ツール」として扱うのではなく、科学の守護者として位置付ける設計です。教員が「使われている」と感じることなく、共に未来を作るパートナーとして参画します。')

doc.add_page_break()

# ===== 社員の童覚醒 =====
add_heading(doc, '4．社員の"童"覚醒プログラム', level=1)

add_body(doc, '　小・中・高校においてアプリケーションエンジニアを中心とした社員も交流させ、サイエンスQ&Aを実施します。これは教育支援であると同時に、社員自身の「童」を覚醒させ、新たな気づきを得させる人材育成プログラムです。')

add_heading(doc, '社員にとっての価値', level=2)

add_bullet(doc, '自社製品の価値を子供の「なぜ？」を通じて再発見する')
add_bullet(doc, '「当たり前」を問い直す習慣が戻り、技術革新の芽が育つ')
add_bullet(doc, '未来の顧客（科学者）の視点を体感する')
add_bullet(doc, '科学への情熱を原点に返ることで、仕事への意義が深まる')

add_body(doc, '　このプログラムは「コスト」ではなく「人材投資」として計上できる性質を持ちます。')

doc.add_page_break()

# ===== フェーズ設計 =====
add_heading(doc, '5．フェーズ設計', level=1)

add_body(doc, '　継続的な成果を生み出すため、段階的なフェーズ設計を採用します。')

doc.add_paragraph()

add_phase_box(doc, 'Phase 1', 'パイロット実施（Year 1）', [
    'パイロット校 3〜5校を選定',
    'ラヴォワジェ型エバンジェリスト教員の育成',
    '成功事例の確立とドキュメント化',
    'プログラム内容の検証・改善'
])

doc.add_paragraph()

add_phase_box(doc, 'Phase 2', 'ネットワーク化（Year 2〜3）', [
    'エバンジェリスト教員ネットワークの構築',
    '他校・他地域への展開',
    'サイエンスQ&A の本格実施',
    '成功事例の共有プラットフォーム整備'
])

doc.add_paragraph()

add_phase_box(doc, 'Phase 3', 'データとネットワーク効果（Year 4〜）', [
    'データ量のネットワーク効果による自律的拡散',
    '参加校・参加生徒数の定量的測定',
    'プログラムの標準化と再現性の確立',
    '長期的ブランド資産としての評価'
])

doc.add_paragraph()

add_body(doc, '　「いつ終わるか分からない投資」ではなく、マイルストーンを持つ戦略的投資として推進します。')

doc.add_page_break()

# ===== 結語 =====
add_heading(doc, '結語', level=1)

add_body(doc, '　この企画が生み出す価値を一言で表すならば：')

add_quote(doc, '今日、電子顕微鏡の接眼レンズを覗いて目を輝かせた少女が、\n20年後、ノーベル賞の授賞式でその瞬間を語るかもしれない。\nその体験を提供できるのは、我々だけです。')

add_body(doc, '　未来の科学者が科学に触れ、新しい発見をする場面に立ち会う——　このような光景に巡り会うことができるのは、まさに我々です。我々こそが、未来の科学者へ頼もしい仲間としての理科学機器を提供できる、そのような企画です。')

doc.add_paragraph()

add_body(doc, '　皆様の中にいる童（わらべ）は、まだあなたの中にいる。')
add_body(doc, '　その当時のままの眼差しで、この企画に耳を傾けていただけますか。')

doc.add_paragraph()
doc.add_paragraph()

p_end = doc.add_paragraph()
p_end.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p_end.add_run('以上')
set_font(run, size=11)

# 保存
output_path = '/home/user/demonstration0127/Great_Attractor_企画提案書.docx'
doc.save(output_path)
print(f'Saved: {output_path}')
