from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from PIL import Image

OUT = Path.home() / 'Desktop' / '基于Django的大学智能排课算法与系统开发_本科答辩PPT.pptx'
BACKUP = Path.home() / 'Desktop' / 'defense_ppt_jinranran.pptx'
IMG_DIR = Path('D:/') / '毕设' / '论文图'
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
W, H = prs.slide_width, prs.slide_height
NAVY=RGBColor(28,45,74); BLUE=RGBColor(43,105,168); GREEN=RGBColor(44,132,117)
ORANGE=RGBColor(222,142,64); RED=RGBColor(180,74,74); GREY=RGBColor(92,101,116)
BLACK=RGBColor(30,30,30); WHITE=RGBColor(255,255,255); LIGHT=RGBColor(248,250,252)
LIGHT_BLUE=RGBColor(231,240,250); LIGHT_GREEN=RGBColor(232,245,241); LIGHT_GREY=RGBColor(244,246,248)
MID_GREY=RGBColor(190,198,210)
FONT='Microsoft YaHei'

def font(run, size=18, bold=False, color=BLACK):
    run.font.name=FONT; run.font.size=Pt(size); run.font.bold=bold; run.font.color.rgb=color

def bg(slide):
    slide.background.fill.solid(); slide.background.fill.fore_color.rgb=WHITE
    top=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,0,0,W,Inches(0.09))
    top.fill.solid(); top.fill.fore_color.rgb=BLUE; top.line.fill.background()

def title(slide, text, sub=None):
    box=slide.shapes.add_textbox(Inches(0.62),Inches(0.35),Inches(9.5),Inches(0.62))
    tf=box.text_frame; tf.clear(); tf.margin_left=0
    p=tf.paragraphs[0]; p.text=text
    for r in p.runs: font(r,28,True,NAVY)
    if sub:
        s=slide.shapes.add_textbox(Inches(0.66),Inches(0.94),Inches(9.2),Inches(0.35))
        st=s.text_frame; st.clear(); st.margin_left=0
        p=st.paragraphs[0]; p.text=sub
        for r in p.runs: font(r,12,False,GREY)

def footer(slide, idx):
    ln=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(0.65),Inches(7.12),Inches(12.05),Inches(0.01))
    ln.fill.solid(); ln.fill.fore_color.rgb=RGBColor(225,230,236); ln.line.fill.background()
    tx=slide.shapes.add_textbox(Inches(0.65),Inches(7.16),Inches(8.5),Inches(0.23))
    tf=tx.text_frame; tf.clear(); tf.margin_left=0
    p=tf.paragraphs[0]; p.text='基于 Django 的大学智能排课算法与系统开发'
    for r in p.runs: font(r,8,False,GREY)
    pg=slide.shapes.add_textbox(Inches(12.15),Inches(7.14),Inches(0.55),Inches(0.25))
    tf=pg.text_frame; tf.clear(); p=tf.paragraphs[0]; p.text=str(idx); p.alignment=PP_ALIGN.RIGHT
    for r in p.runs: font(r,9,False,GREY)

def bullets(slide, items, x,y,w,h,size=18):
    box=slide.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    tf=box.text_frame; tf.clear(); tf.word_wrap=True; tf.margin_left=Inches(0.03); tf.margin_top=0
    for i,it in enumerate(items):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.text=it; p.space_after=Pt(5); p.line_spacing=1.12
        for r in p.runs: font(r,size,False,BLACK)

def card(slide,x,y,w,h,head,body,fill,accent):
    sh=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb=fill; sh.line.color.rgb=RGBColor(216,223,232)
    bar=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(0.08),Inches(h))
    bar.fill.solid(); bar.fill.fore_color.rgb=accent; bar.line.fill.background()
    tx=slide.shapes.add_textbox(Inches(x+0.22),Inches(y+0.15),Inches(w-0.34),Inches(h-0.25))
    tf=tx.text_frame; tf.clear(); tf.word_wrap=True; tf.margin_left=0; tf.margin_right=0
    p=tf.paragraphs[0]; p.text=head
    for r in p.runs: font(r,16,True,NAVY)
    p=tf.add_paragraph(); p.text=body; p.space_before=Pt(7); p.line_spacing=1.12
    for r in p.runs: font(r,13,False,GREY)

def image_fit(slide,path,x,y,w,h):
    path=Path(path)
    if not path.exists():
        placeholder(slide,x,y,w,h,'图片占位',path.name); return
    im=Image.open(path); iw,ih=im.size; br=w/h; ir=iw/ih
    if ir>br: pw=w; ph=w/ir
    else: ph=h; pw=h*ir
    slide.shapes.add_picture(str(path),Inches(x+(w-pw)/2),Inches(y+(h-ph)/2),Inches(pw),Inches(ph))

def placeholder(slide,x,y,w,h,head,body='后续补充系统运行截图'):
    sh=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb=RGBColor(250,251,253); sh.line.color.rgb=MID_GREY; sh.line.width=Pt(1.3)
    tf=sh.text_frame; tf.clear(); tf.vertical_anchor=MSO_ANCHOR.MIDDLE; tf.word_wrap=True
    p=tf.paragraphs[0]; p.text=head; p.alignment=PP_ALIGN.CENTER
    for r in p.runs: font(r,17,True,NAVY)
    p=tf.add_paragraph(); p.text=body; p.alignment=PP_ALIGN.CENTER; p.space_before=Pt(8)
    for r in p.runs: font(r,12,False,GREY)

def metric(slide,x,y,val,label,color):
    sh=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(y),Inches(1.9),Inches(0.88))
    sh.fill.solid(); sh.fill.fore_color.rgb=LIGHT; sh.line.color.rgb=RGBColor(220,226,234)
    tf=sh.text_frame; tf.clear(); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=tf.paragraphs[0]; p.text=val; p.alignment=PP_ALIGN.CENTER
    for r in p.runs: font(r,22,True,color)
    p=tf.add_paragraph(); p.text=label; p.alignment=PP_ALIGN.CENTER
    for r in p.runs: font(r,10,False,GREY)

def flow_step(slide,i,num,head,desc):
    top=1.48+i*1.0
    pill=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(1.05),Inches(top+0.02),Inches(0.45),Inches(0.38))
    pill.fill.solid(); pill.fill.fore_color.rgb=BLUE; pill.line.color.rgb=BLUE
    tf=pill.text_frame; tf.clear(); tf.vertical_anchor=MSO_ANCHOR.MIDDLE; p=tf.paragraphs[0]; p.text=str(num); p.alignment=PP_ALIGN.CENTER
    for r in p.runs: font(r,12,True,WHITE)
    tx=slide.shapes.add_textbox(Inches(1.65),Inches(top),Inches(10.1),Inches(0.72))
    tf=tx.text_frame; tf.clear(); tf.word_wrap=True; tf.margin_left=0
    p=tf.paragraphs[0]; p.text=head
    for r in p.runs: font(r,17,True,NAVY)
    p=tf.add_paragraph(); p.text=desc; p.space_before=Pt(1)
    for r in p.runs: font(r,14,False,GREY)

# 1
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s)
band=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,0,0,Inches(0.22),H); band.fill.solid(); band.fill.fore_color.rgb=BLUE; band.line.fill.background()
t=s.shapes.add_textbox(Inches(0.85),Inches(1.25),Inches(10.9),Inches(1.35)); tf=t.text_frame; tf.clear(); tf.word_wrap=True
p=tf.paragraphs[0]; p.text='基于 Django 的大学智能排课算法与系统开发'; p.line_spacing=1.0
for r in p.runs: font(r,36,True,NAVY)
sub=s.shapes.add_textbox(Inches(0.9),Inches(2.85),Inches(8.8),Inches(0.42)); tf=sub.text_frame; tf.clear(); p=tf.paragraphs[0]; p.text='本科毕业设计答辩汇报'
for r in p.runs: font(r,20,False,BLUE)
for i,(k,v) in enumerate([('答辩人','金冉冉'),('专业','计算机科学与技术'),('指导教师','姜琴'),('学院','计算机学院、软件学院'),('时间','2026 年 5 月')]):
    tx=s.shapes.add_textbox(Inches(0.95+(i%3)*3.4),Inches(4.35+(i//3)*0.45),Inches(3.1),Inches(0.3)); tf=tx.text_frame; tf.clear(); p=tf.paragraphs[0]; p.text=f'{k}：{v}'
    for r in p.runs: font(r,12,False,GREY)
footer(s,1)

# 2
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'汇报提纲','5-10 分钟：先讲问题，再讲方法，最后讲结果')
for i,item in enumerate([('选题目的与意义','为什么需要智能排课系统'),('资料与主要方法','论文资料、系统代码和算法路线'),('系统设计与实现','架构、数据模型、核心功能'),('测试结果与结论','完成率、冲突校验和系统价值'),('不足与展望','当前边界和后续改进方向')]):
    flow_step(s,i,i+1,item[0],item[1])
footer(s,2)

# 3
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'选题目的与意义')
card(s,0.85,1.35,3.75,1.55,'现实问题','人工排课依赖经验，遇到多班级、多教师、多教室场景时，容易出现冲突发现滞后、调整成本高等问题。',LIGHT_BLUE,BLUE)
card(s,4.85,1.35,3.75,1.55,'问题本质','高校排课属于多约束组合优化问题，需要同时考虑教师、班级、教室、课程类型和时间片等条件。',LIGHT_GREEN,GREEN)
card(s,8.85,1.35,3.75,1.55,'系统价值','系统化处理能够让课表可生成、可查询、可调整、可追踪，减轻教务人员重复工作。',RGBColor(255,246,234),ORANGE)
bullets(s,['研究目标：面向院系级教学管理场景，构建一个可运行的智能排课系统。','核心关注：不是单纯“排出课表”，而是把自动排课、人工调整和过程记录放到同一业务流程中。','技术选择：使用 Python + Django 完成 Web 系统、数据建模和排课逻辑实现。'],1.05,3.55,11.3,2.2,18); footer(s,3)

# 4
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'所采用资料与主要方法')
card(s,0.85,1.28,3.55,2.05,'资料来源','开题报告、任务书、论文正文、系统代码、数据库测试数据，以及排课问题与 Django 开发相关文献。',LIGHT_GREY,BLUE)
card(s,4.72,1.28,3.55,2.05,'开发方法','按照需求分析、总体设计、数据库设计、编码实现和测试验证的流程推进，保持论文和系统实现一致。',LIGHT_GREY,GREEN)
card(s,8.59,1.28,3.55,2.05,'算法方法','采用约束筛选、启发式排序、候选评分、回溯搜索和贪心补排相结合的排课策略。',LIGHT_GREY,ORANGE)
for i,st in enumerate(['业务需求分析','数据模型设计','约束与算法设计','系统功能实现','测试与结果分析']):
    x=0.95+i*2.45; box=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(4.55),Inches(1.85),Inches(0.62)); box.fill.solid(); box.fill.fore_color.rgb=LIGHT; box.line.color.rgb=RGBColor(213,222,233)
    tf=box.text_frame; tf.clear(); tf.vertical_anchor=MSO_ANCHOR.MIDDLE; p=tf.paragraphs[0]; p.text=st; p.alignment=PP_ALIGN.CENTER
    for r in p.runs: font(r,13,True,NAVY)
    if i<4:
        arr=s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,Inches(x+1.88),Inches(4.73),Inches(0.42),Inches(0.25)); arr.fill.solid(); arr.fill.fore_color.rgb=BLUE; arr.line.fill.background()
footer(s,4)

# 5
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'系统需求与业务流程')
image_fit(s,IMG_DIR/'图3.2_核心业务流程图.png',0.75,1.15,4.55,5.55)
bullets(s,['用户角色：管理员和教师，两类入口分别对应不同权限。','管理员：维护基础数据、管理教学任务、执行自动排课、手工调整和查看课表。','教师：查看个人课表，维护个人可用时间，为自动排课提供约束输入。','业务闭环：数据准备 → 自动排课 → 结果查看 → 人工调整 → 日志记录。'],5.75,1.55,6.55,4.6,18); footer(s,5)

# 6
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'系统总体架构')
image_fit(s,IMG_DIR/'图4.1_系统总体架构图.png',0.75,1.12,6.35,5.65)
bullets(s,['用户界面层：登录、管理端、教师端和课表查询页面。','业务服务层：处理请求、权限判断、表单校验和业务规则。','算法处理层：自动排课、候选筛选、评分排序和冲突检测。','数据持久化层：通过 Django ORM 保存基础数据、课表结果和调整日志。'],7.35,1.65,5.35,4.3,17); footer(s,6)

# 7
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'数据库模型设计')
image_fit(s,IMG_DIR/'图4.3_系统E-R图.png',0.65,1.1,7.0,5.8)
bullets(s,['核心对象：教师、班级、课程、教室、时间片、教学任务和排课记录。','CourseOffering 将课程、教师和班级绑定为具体教学任务，是排课算法的直接输入。','ScheduleEntry 保存最终安排，ScheduleAdjustmentLog 记录自动排课和人工调整过程。','模型关系与系统代码保持一致，便于后续查询、校验和维护。'],7.95,1.45,4.75,4.95,16); footer(s,7)

# 8
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'智能排课算法设计')
image_fit(s,IMG_DIR/'图5.2_多约束排课算法流程图.png',0.72,1.02,4.9,6.05)
card(s,6.05,1.2,2.95,1.2,'候选筛选','教师可用时间、教室容量、教室类型、已有课表冲突',LIGHT_GREY,BLUE)
card(s,9.35,1.2,2.95,1.2,'任务排序','优先安排候选资源少、约束更紧的教学任务',LIGHT_GREY,GREEN)
card(s,6.05,2.72,2.95,1.2,'评分函数','兼顾教师日负载、班级日负载、任务分布和教室使用',LIGHT_GREY,ORANGE)
card(s,9.35,2.72,2.95,1.2,'搜索策略','回溯搜索为主，复杂场景下用贪心补排兜底',LIGHT_GREY,RED)
bullets(s,['算法不是追求形式复杂，而是让排课结果可解释、可维护。','自动排课与手工调整共用冲突校验逻辑，避免人工修改破坏课表一致性。'],6.15,4.55,6.1,1.55,17); footer(s,8)

# 9
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'系统实现展示','系统截图位置已预留，后续可替换为真实运行界面')
for x,y,head in [(0.82,1.25,'登录界面截图'),(4.78,1.25,'管理员首页/数据概览截图'),(8.74,1.25,'排课中心截图'),(0.82,3.82,'课表查询截图'),(4.78,3.82,'教师工作台截图'),(8.74,3.82,'教师可用时间维护截图')]: placeholder(s,x,y,3.8,2.05,head)
footer(s,9)

# 10
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'手工排课与冲突校验')
image_fit(s,IMG_DIR/'图5.3_手工排课冲突校验流程图.png',0.75,1.25,5.9,5.45)
bullets(s,['手工排课不是绕开规则，而是在同一套约束体系下完成局部调整。','校验内容：教室容量与类型、节次上限、教师可用时间、教师/班级/教室占用冲突。','调整成功后写入 ScheduleEntry，并记录 ScheduleAdjustmentLog，方便后续追踪。'],7.05,1.65,5.45,3.45,18); footer(s,10)

# 11
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'测试结果与结论')
for args in [(0.85,1.22,'31/31','已排/总节次',BLUE),(3.05,1.22,'100.0%','课表完成率',GREEN),(5.25,1.22,'0','未排节次',ORANGE),(7.45,1.22,'11.1%','教室利用率',RED),(9.65,1.22,'15','教学任务数',BLUE)]: metric(s,*args)
image_fit(s,IMG_DIR/'图7.1_测试数据与排课指标图.png',0.85,2.35,6.05,3.85)
bullets(s,['功能测试覆盖登录权限、基础数据维护、自动排课、手工排课校验、课表查询和删除保护。','当前测试数据下，全部教学任务节次均成功排入课表。','未发现教师、班级、教室三类硬冲突，说明约束校验逻辑有效。'],7.25,2.45,5.2,3.3,17); footer(s,11)

# 12
s=prs.slides.add_slide(prs.slide_layouts[6]); bg(s); title(s,'研究价值、不足与展望')
card(s,0.8,1.22,3.7,2.1,'研究价值','实现了从基础数据维护、自动排课、手工调整到日志追踪的完整业务闭环，为院系级排课管理提供可运行原型。',LIGHT_BLUE,BLUE)
card(s,4.82,1.22,3.7,2.1,'不足之处','当前更适合中小规模排课场景，单双周安排、合班课程、复杂教师偏好等规则仍可继续扩展。',RGBColor(255,247,236),ORANGE)
card(s,8.84,1.22,3.7,2.1,'后续展望','后续可引入遗传算法、模拟退火、多目标优化，或采用前后端分离架构提升交互与扩展能力。',LIGHT_GREEN,GREEN)
q=s.shapes.add_textbox(Inches(1.05),Inches(4.55),Inches(11.25),Inches(1.2)); tf=q.text_frame; tf.clear(); tf.word_wrap=True; p=tf.paragraphs[0]; p.text='本课题的重点不只是“生成一张课表”，而是让排课结果可用、可查、可调、可追踪。'; p.alignment=PP_ALIGN.CENTER
for r in p.runs: font(r,24,True,NAVY)
tx=s.shapes.add_textbox(Inches(4.9),Inches(6.1),Inches(3.5),Inches(0.5)); tf=tx.text_frame; tf.clear(); p=tf.paragraphs[0]; p.text='谢谢各位老师！'; p.alignment=PP_ALIGN.CENTER
for r in p.runs: font(r,22,True,BLUE)
footer(s,12)

prs.save(OUT)
prs.save(BACKUP)
print(OUT)
