"""Generate PPT for Unit 2 Lesson 1 - Get Ready (with illustrations)"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

SKY_BLUE = RGBColor(0x4F, 0xC3, 0xF7)
GRASS_GREEN = RGBColor(0x81, 0xC7, 0x84)
SUNNY_ORANGE = RGBColor(0xFF, 0xB7, 0x4D)
CORAL_PINK = RGBColor(0xF4, 0x8F, 0xB1)
CREAM_BG = RGBColor(0xFF, 0xF8, 0xE1)
DARK_TEXT = RGBColor(0x37, 0x47, 0x4F)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GREEN_BG = RGBColor(0xE8, 0xF5, 0xE9)
LIGHT_BLUE_BG = RGBColor(0xE3, 0xF2, 0xFD)
GRAY_TEXT = RGBColor(0x9E, 0x9E, 0x9E)
MED_GRAY = RGBColor(0x78, 0x78, 0x78)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

IMG_DIR = "/home/chenbohan/Documents/ppt/img"
TB_ASSETS = "/home/chenbohan/.cursor/projects/home-chenbohan-Documents-ppt/assets"

def add_bg(slide, color):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    s.fill.solid(); s.fill.fore_color.rgb = color; s.line.fill.background()

def add_wave(slide, color, h=Inches(0.8)):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, SLIDE_H - h, SLIDE_W, h)
    s.fill.solid(); s.fill.fore_color.rgb = color; s.line.fill.background()

def rbox(slide, x, y, w, h, fill, border=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = fill
    if border: s.line.color.rgb = border; s.line.width = Pt(2)
    else: s.line.fill.background()
    return s

def circ(slide, x, y, sz, color):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, sz, sz)
    s.fill.solid(); s.fill.fore_color.rgb = color; s.line.fill.background()
    return s

def txt(slide, text, x, y, w, h, sz=20, color=DARK_TEXT, bold=False, align=PP_ALIGN.LEFT, font="Calibri"):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.text = text; p.font.size = Pt(sz)
    p.font.color.rgb = color; p.font.bold = bold; p.font.name = font; p.alignment = align
    return tb

def img(slide, path, x, y, w=None, h=None):
    kwargs = {"left": x, "top": y}
    if w: kwargs["width"] = w
    if h: kwargs["height"] = h
    return slide.shapes.add_picture(path, **kwargs)

def snum(slide, n):
    circ(slide, SLIDE_W - Inches(0.65), SLIDE_H - Inches(0.55), Inches(0.4), SKY_BLUE)
    txt(slide, str(n), SLIDE_W - Inches(0.63), SLIDE_H - Inches(0.53),
        Inches(0.36), Inches(0.36), sz=13, color=WHITE, align=PP_ALIGN.CENTER)

def plabel(slide):
    txt(slide, "Period 1 · Get Ready", Inches(0.3), SLIDE_H - Inches(0.45),
        Inches(3), Inches(0.3), sz=10, color=GRAY_TEXT)


# ===== SLIDE 1: Cover =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, SKY_BLUE)
add_wave(sl, GRASS_GREEN, Inches(2.2))
# Camp illustration
img(sl, f"{IMG_DIR}/camp_scene.png", Inches(0.3), Inches(0.3), w=Inches(5.5), h=Inches(4.6))
# Title card
rbox(sl, Inches(6.0), Inches(0.8), Inches(6.8), Inches(4.5), WHITE)
txt(sl, "Unit 2", Inches(6.5), Inches(1.0), Inches(6), Inches(0.7), sz=26, color=SKY_BLUE, bold=True)
txt(sl, "How do we make\nfriends?", Inches(6.5), Inches(1.7), Inches(6), Inches(1.8), sz=44, color=DARK_TEXT, bold=True)
txt(sl, "Period 1 · Get Ready", Inches(6.5), Inches(3.5), Inches(6), Inches(0.5), sz=22, color=MED_GRAY)
txt(sl, "Things We Do with Friends", Inches(6.5), Inches(4.0), Inches(6), Inches(0.5), sz=20, color=SUNNY_ORANGE, bold=True)
# Day badge
circ(sl, Inches(11.5), Inches(5.5), Inches(1.2), SUNNY_ORANGE)
txt(sl, "Day\n1", Inches(11.55), Inches(5.6), Inches(1.1), Inches(1.0), sz=24, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
snum(sl, 1)


# ===== SLIDE 2: Learning Objectives =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "Learning Objectives", Inches(0.8), Inches(0.4), Inches(8), Inches(0.8), sz=36, color=SKY_BLUE, bold=True)
for i, (en, cn) in enumerate([
    ("Name different activities we do with friends", "说出和朋友一起做的活动"),
    ("Say \"I like ___ with my friends.\"", "用简单句表达喜好")
]):
    y = Inches(1.8) + Inches(i * 2.2)
    circ(sl, Inches(1.2), y, Inches(0.8), SKY_BLUE)
    txt(sl, f"0{i+1}", Inches(1.3), y + Inches(0.12), Inches(0.6), Inches(0.55), sz=28, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    txt(sl, en, Inches(2.5), y + Inches(0.05), Inches(9), Inches(0.6), sz=24, color=DARK_TEXT, bold=True)
    txt(sl, cn, Inches(2.5), y + Inches(0.7), Inches(9), Inches(0.5), sz=18, color=GRAY_TEXT)
snum(sl, 2); plabel(sl)


# ===== SLIDE 3: Welcome =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "Welcome to Sunny Summer Camp!", Inches(0.8), Inches(0.4), Inches(12), Inches(0.8), sz=36, color=SKY_BLUE, bold=True)
# Camp scene image
img(sl, f"{IMG_DIR}/camp_scene.png", Inches(2.5), Inches(1.5), w=Inches(8.3), h=Inches(4.5))
# Speech bubble
rbox(sl, Inches(3.0), Inches(5.5), Inches(7.3), Inches(0.9), SKY_BLUE)
txt(sl, "\"I'm your camp leader. Are you ready for fun?\"", Inches(3.3), Inches(5.6),
    Inches(6.8), Inches(0.7), sz=22, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
snum(sl, 3); plabel(sl)


# ===== SLIDE 4: Look and Answer =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "Look and Answer", Inches(0.8), Inches(0.4), Inches(8), Inches(0.8), sz=36, color=SKY_BLUE, bold=True)
# Textbook p12 image
img(sl, f"{IMG_DIR}/textbook_p12.png", Inches(0.5), Inches(1.4), w=Inches(6.5), h=Inches(5.2))
# Question bubbles
for i, q in enumerate(["How many people do you see?", "Are they a family or friends?", "How do they feel?"]):
    y = Inches(1.8) + Inches(i * 1.5)
    rbox(sl, Inches(7.5), y, Inches(5.2), Inches(1.0), SKY_BLUE)
    txt(sl, q, Inches(7.8), y + Inches(0.15), Inches(4.8), Inches(0.7), sz=22, color=WHITE, bold=True)
snum(sl, 4); plabel(sl)


# ===== SLIDES 5-9: Activities =====
activities = [
    ("play a game", "做游戏", "activity_game.png", "I like to play a game with my friends.", None),
    ("take a photo", "拍照", "activity_photo.png", "I like to take a photo with my friends.", None),
    ("row a boat", "划船", "activity_boat.png", "I like to row a boat with my friends.", "⚠️ 注意发音：row /rəʊ/"),
    ("tell a story", "讲故事", "activity_story.png", "I like to tell a story to my friends.", None),
    ("climb a mountain", "爬山", "activity_mountain.png", "I like to climb a mountain with my friends.", None),
]

for idx, (en, cn, pic, ex, note) in enumerate(activities):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
    # Illustration
    rbox(sl, Inches(0.5), Inches(0.5), Inches(5.8), Inches(5.0), WHITE, SKY_BLUE)
    img(sl, f"{IMG_DIR}/{pic}", Inches(0.7), Inches(0.7), w=Inches(5.4), h=Inches(4.5))
    # Text area
    hi_color = CORAL_PINK if en == "row a boat" else SKY_BLUE
    txt(sl, en, Inches(7.0), Inches(1.2), Inches(5.5), Inches(1.0), sz=42, color=hi_color, bold=True)
    txt(sl, cn, Inches(7.0), Inches(2.4), Inches(5.5), Inches(0.6), sz=24, color=GRAY_TEXT)
    # Example sentence box
    rbox(sl, Inches(7.0), Inches(3.5), Inches(5.5), Inches(1.0), LIGHT_GREEN_BG, GRASS_GREEN)
    txt(sl, ex, Inches(7.3), Inches(3.65), Inches(5.0), Inches(0.7), sz=18, color=DARK_TEXT)
    # Special note for row
    if note:
        rbox(sl, Inches(7.0), Inches(4.8), Inches(5.5), Inches(0.8), RGBColor(0xFC, 0xE4, 0xEC), CORAL_PINK)
        txt(sl, note, Inches(7.3), Inches(4.9), Inches(5.0), Inches(0.5), sz=18, color=CORAL_PINK, bold=True)
    snum(sl, idx + 5); plabel(sl)


# ===== SLIDE 10: All Activities =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "Our Camp Activities!", Inches(0.8), Inches(0.2), Inches(8), Inches(0.7), sz=36, color=SKY_BLUE, bold=True)

cards = [
    ("play a game", "activity_game.png"), ("take a photo", "activity_photo.png"),
    ("row a boat", "activity_boat.png"), ("tell a story", "activity_story.png"),
    ("climb a mountain", "activity_mountain.png")
]
positions = [(Inches(0.4), Inches(1.2)), (Inches(4.6), Inches(1.2)), (Inches(8.8), Inches(1.2)),
             (Inches(2.2), Inches(4.0)), (Inches(6.6), Inches(4.0))]

for (name, pic), (x, y) in zip(cards, positions):
    rbox(sl, x, y, Inches(3.8), Inches(2.5), WHITE, SKY_BLUE)
    img(sl, f"{IMG_DIR}/{pic}", x + Inches(0.5), y + Inches(0.1), w=Inches(2.8), h=Inches(1.6))
    txt(sl, name, x + Inches(0.1), y + Inches(1.8), Inches(3.6), Inches(0.6), sz=20, color=DARK_TEXT, bold=True, align=PP_ALIGN.CENTER)
snum(sl, 10); plabel(sl)


# ===== SLIDE 11: Listen Point Say =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "A. Listen, Point and Say", Inches(0.8), Inches(0.4), Inches(10), Inches(0.8), sz=36, color=SKY_BLUE, bold=True)
# Full textbook page
img(sl, f"{IMG_DIR}/textbook_p12.png", Inches(1.5), Inches(1.5), w=Inches(7.0), h=Inches(5.0))
# Instruction
rbox(sl, Inches(9.0), Inches(2.5), Inches(3.8), Inches(2.5), LIGHT_BLUE_BG, SKY_BLUE)
txt(sl, "🔊", Inches(9.5), Inches(2.7), Inches(3), Inches(1.0), sz=50, color=DARK_TEXT, align=PP_ALIGN.CENTER)
txt(sl, "Listen and\npoint!", Inches(9.3), Inches(3.6), Inches(3.5), Inches(1.0), sz=26, color=SKY_BLUE, bold=True, align=PP_ALIGN.CENTER)
snum(sl, 11); plabel(sl)


# ===== SLIDE 12: TPR =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "Listen and Do!", Inches(0.8), Inches(0.4), Inches(10), Inches(0.8), sz=36, color=SUNNY_ORANGE, bold=True)
# Two cards
rbox(sl, Inches(0.8), Inches(1.5), Inches(5.5), Inches(4.0), SKY_BLUE)
txt(sl, "👂 I say", Inches(1.5), Inches(1.8), Inches(4), Inches(0.8), sz=34, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
txt(sl, "⬇️", Inches(1.5), Inches(2.8), Inches(4), Inches(0.8), sz=34, color=WHITE, align=PP_ALIGN.CENTER)
txt(sl, "🏃 You do!", Inches(1.5), Inches(3.6), Inches(4), Inches(0.8), sz=34, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

rbox(sl, Inches(7.0), Inches(1.5), Inches(5.5), Inches(4.0), SUNNY_ORANGE)
txt(sl, "🎬 I do", Inches(7.5), Inches(1.8), Inches(4.5), Inches(0.8), sz=34, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
txt(sl, "⬇️", Inches(7.5), Inches(2.8), Inches(4.5), Inches(0.8), sz=34, color=WHITE, align=PP_ALIGN.CENTER)
txt(sl, "🗣️ You say!", Inches(7.5), Inches(3.6), Inches(4.5), Inches(0.8), sz=34, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
snum(sl, 12); plabel(sl)


# ===== SLIDE 13: Act and Guess =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, LIGHT_GREEN_BG)
txt(sl, "Group Activity: Act and Guess 🎭", Inches(0.8), Inches(0.3), Inches(12), Inches(0.8), sz=36, color=SUNNY_ORANGE, bold=True)

steps = [("①", "Pick a card 🃏", "抽一张卡片"), ("②", "Act it out 🎬", "用动作表演（不能说话！）"),
         ("③", "Others guess 💬", "猜英文词组"), ("④", "Say it in English! 🗣️", "大声说出来")]
for i, (num, en, cn) in enumerate(steps):
    y = Inches(1.5) + Inches(i * 1.3)
    circ(sl, Inches(0.8), y, Inches(0.65), SUNNY_ORANGE)
    txt(sl, num, Inches(0.87), y + Inches(0.08), Inches(0.5), Inches(0.5), sz=22, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    txt(sl, en, Inches(1.8), y + Inches(0.05), Inches(5.5), Inches(0.5), sz=24, color=DARK_TEXT, bold=True)
    txt(sl, cn, Inches(1.8), y + Inches(0.55), Inches(5.5), Inches(0.4), sz=16, color=MED_GRAY)

# Right: activity card images
for i, (name, pic) in enumerate(cards[:4]):
    x = Inches(8.0) + Inches((i % 2) * 2.5)
    y = Inches(1.5) + Inches((i // 2) * 2.2)
    rbox(sl, x, y, Inches(2.2), Inches(1.8), WHITE, SUNNY_ORANGE)
    img(sl, f"{IMG_DIR}/{pic}", x + Inches(0.15), y + Inches(0.1), w=Inches(1.9), h=Inches(1.1))
    txt(sl, name.split()[0] + "...", x + Inches(0.1), y + Inches(1.25), Inches(2.0), Inches(0.4), sz=12, color=DARK_TEXT, align=PP_ALIGN.CENTER)

rbox(sl, Inches(0.8), Inches(6.0), Inches(11.7), Inches(0.8), SUNNY_ORANGE)
txt(sl, "⭐ Activity Star = Most points!", Inches(1.2), Inches(6.1), Inches(11), Inches(0.5), sz=22, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
snum(sl, 13)


# ===== SLIDE 14: Let's Chant =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, SKY_BLUE, Inches(1.0))
txt(sl, "Let's Chant! 🎵", Inches(0.8), Inches(0.3), Inches(10), Inches(0.8), sz=36, color=SKY_BLUE, bold=True)
rbox(sl, Inches(1.5), Inches(1.3), Inches(10.3), Inches(3.5), WHITE, SKY_BLUE)
txt(sl, "🎵  Let's play a game, come with me!", Inches(2.0), Inches(1.8), Inches(9), Inches(0.8), sz=30, color=DARK_TEXT, bold=True)
txt(sl, "🎵  One, two, three, we are happy!", Inches(2.0), Inches(2.8), Inches(9), Inches(0.8), sz=30, color=SUNNY_ORANGE, bold=True)
txt(sl, "👏 Stand up! Clap and chant!", Inches(2.0), Inches(3.8), Inches(9), Inches(0.6), sz=24, color=GRASS_GREEN, bold=True)
txt(sl, "替换 5 个词组: play a game → take a photo → row a boat → tell a story → climb a mountain",
    Inches(1.0), Inches(5.0), Inches(11), Inches(0.8), sz=16, color=MED_GRAY, align=PP_ALIGN.CENTER)
snum(sl, 14); plabel(sl)


# ===== SLIDE 15: Chant Your Turn =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, SKY_BLUE, Inches(1.0))
txt(sl, "Let's Chant — Your Turn! 🎤", Inches(0.8), Inches(0.3), Inches(10), Inches(0.8), sz=36, color=SUNNY_ORANGE, bold=True)
rbox(sl, Inches(0.8), Inches(1.3), Inches(7.5), Inches(3.0), WHITE, SUNNY_ORANGE)
txt(sl, "Let's __________, come with me!", Inches(1.3), Inches(1.8), Inches(7), Inches(0.8), sz=28, color=DARK_TEXT, bold=True)
txt(sl, "One, two, three, we are happy!", Inches(1.3), Inches(2.8), Inches(7), Inches(0.8), sz=28, color=SUNNY_ORANGE, bold=True)

txt(sl, "Word Bank 📝", Inches(9.0), Inches(1.3), Inches(3.8), Inches(0.6), sz=22, color=SKY_BLUE, bold=True)
for i, w in enumerate(["play a game", "take a photo", "row a boat", "tell a story", "climb a mountain"]):
    y = Inches(2.1) + Inches(i * 0.7)
    rbox(sl, Inches(9.0), y, Inches(3.8), Inches(0.55), SKY_BLUE)
    txt(sl, w, Inches(9.2), y + Inches(0.05), Inches(3.4), Inches(0.4), sz=18, color=WHITE, bold=True)
snum(sl, 15); plabel(sl)


# ===== SLIDE 16: Circle and Write =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "B. Circle and Write", Inches(0.8), Inches(0.4), Inches(10), Inches(0.8), sz=36, color=SKY_BLUE, bold=True)
rbox(sl, Inches(1.0), Inches(1.3), Inches(11.3), Inches(1.0), LIGHT_BLUE_BG, SKY_BLUE)
txt(sl, "You are at Summer Camp! What are your 3 favourite activities? Circle and write!",
    Inches(1.5), Inches(1.4), Inches(10.5), Inches(0.8), sz=22, color=DARK_TEXT, bold=True)
img(sl, f"{IMG_DIR}/textbook_p13.png", Inches(2.0), Inches(2.6), w=Inches(9.3), h=Inches(4.2))
snum(sl, 16); plabel(sl)


# ===== SLIDE 17: Camp Poster =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, LIGHT_GREEN_BG)
txt(sl, "Group Activity: My Camp Poster 🎨", Inches(0.8), Inches(0.3), Inches(12), Inches(0.8), sz=36, color=GRASS_GREEN, bold=True)

steps2 = [("①", "Draw your favourite activity ✏️"), ("②", "Write the English phrase 📝"),
          ("③", "Share: \"I like _____.\" 🗣️"), ("④", "Show: \"We like _____.\" 📣")]
for i, (num, text) in enumerate(steps2):
    y = Inches(1.4) + Inches(i * 1.1)
    circ(sl, Inches(0.8), y, Inches(0.6), GRASS_GREEN)
    txt(sl, num, Inches(0.87), y + Inches(0.08), Inches(0.45), Inches(0.45), sz=20, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    txt(sl, text, Inches(1.8), y + Inches(0.08), Inches(5.5), Inches(0.5), sz=22, color=DARK_TEXT, bold=True)

# Poster preview with activity images
rbox(sl, Inches(7.8), Inches(1.2), Inches(5.0), Inches(4.5), WHITE, GRASS_GREEN)
txt(sl, "Our Favourite Camp Activities", Inches(8.0), Inches(1.3), Inches(4.6), Inches(0.5), sz=18, color=GRASS_GREEN, bold=True, align=PP_ALIGN.CENTER)
for i, (_, pic) in enumerate(cards[:4]):
    x = Inches(8.1) + Inches((i % 2) * 2.3)
    y = Inches(2.0) + Inches((i // 2) * 1.7)
    img(sl, f"{IMG_DIR}/{pic}", x, y, w=Inches(2.0), h=Inches(1.4))

rbox(sl, Inches(0.5), Inches(5.8), Inches(12.3), Inches(0.9), SKY_BLUE)
txt(sl, "\"I like _____ (activity).\"    |    \"We like _____.\"",
    Inches(1.0), Inches(5.9), Inches(11.5), Inches(0.6), sz=24, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
snum(sl, 17)


# ===== SLIDE 18: Show Time =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "Show Time! 🌟", Inches(0.8), Inches(0.4), Inches(10), Inches(0.8), sz=36, color=SUNNY_ORANGE, bold=True)
for i, (label, sent) in enumerate([("Individual 个人:", "\"I like _____ (activity).\""),
                                     ("Group 小组:", "\"We like _____. \"")]):
    y = Inches(1.8) + Inches(i * 2.2)
    txt(sl, label, Inches(2.0), y, Inches(8), Inches(0.5), sz=20, color=MED_GRAY)
    rbox(sl, Inches(2.0), y + Inches(0.6), Inches(9.3), Inches(1.2), WHITE, SKY_BLUE)
    txt(sl, sent, Inches(2.5), y + Inches(0.8), Inches(8.5), Inches(0.7), sz=30, color=DARK_TEXT, bold=True)
# Camp poster mini illustrations
for i, (_, pic) in enumerate(cards[:3]):
    img(sl, f"{IMG_DIR}/{pic}", Inches(0.3) + Inches(i * 0.7), Inches(5.5), w=Inches(1.2), h=Inches(1.0))
snum(sl, 18); plabel(sl)


# ===== SLIDE 19: Look and Tick =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, GRASS_GREEN)
txt(sl, "C. Look and Tick — Which Photos Are About Friends?", Inches(0.8), Inches(0.3), Inches(12), Inches(0.8), sz=32, color=SKY_BLUE, bold=True)
# Use textbook image p13
img(sl, f"{IMG_DIR}/textbook_p13.png", Inches(1.5), Inches(1.3), w=Inches(10.3), h=Inches(5.5))
snum(sl, 19); plabel(sl)


# ===== SLIDE 20: Summary & Homework =====
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, CREAM_BG); add_wave(sl, SKY_BLUE, Inches(1.2))
txt(sl, "What Did We Learn Today? 🌟", Inches(0.8), Inches(0.2), Inches(10), Inches(0.7), sz=36, color=SKY_BLUE, bold=True)

# Left: review with mini images
rbox(sl, Inches(0.5), Inches(1.1), Inches(7.5), Inches(4.5), WHITE, SKY_BLUE)
txt(sl, "Today's Activities", Inches(0.8), Inches(1.2), Inches(4), Inches(0.5), sz=22, color=SKY_BLUE, bold=True)
for i, (name, pic) in enumerate(cards):
    x = Inches(0.8) + Inches((i % 3) * 2.3)
    y = Inches(1.9) + Inches((i // 3) * 1.6)
    img(sl, f"{IMG_DIR}/{pic}", x, y, w=Inches(1.8), h=Inches(1.0))
    txt(sl, name, x, y + Inches(1.05), Inches(1.8), Inches(0.4), sz=12, color=DARK_TEXT, bold=True, align=PP_ALIGN.CENTER)

rbox(sl, Inches(0.5), Inches(4.7), Inches(7.5), Inches(0.7), GRASS_GREEN)
txt(sl, "I like _____ with my friends.", Inches(1.0), Inches(4.8), Inches(7), Inches(0.5), sz=20, color=WHITE, bold=True)

# Right: homework
rbox(sl, Inches(8.3), Inches(1.1), Inches(4.5), Inches(4.3), RGBColor(0xFD, 0xE6, 0x8A), SUNNY_ORANGE)
txt(sl, "Homework 📝", Inches(8.6), Inches(1.3), Inches(4), Inches(0.5), sz=24, color=SUNNY_ORANGE, bold=True)
txt(sl, "✅ Read and spell the\n     5 phrases (p.12)", Inches(8.6), Inches(2.0), Inches(4), Inches(1.0), sz=20, color=DARK_TEXT)
txt(sl, "⭐ Tell your family:\n     \"I like _____.\"", Inches(8.6), Inches(3.2), Inches(4), Inches(1.0), sz=20, color=DARK_TEXT)
txt(sl, "🏕️ Day 1 ✅", Inches(8.6), Inches(4.5), Inches(4), Inches(0.5), sz=18, color=GRASS_GREEN, bold=True)

# Bottom: next time
rbox(sl, Inches(0.5), Inches(5.8), Inches(12.3), Inches(0.8), SKY_BLUE)
txt(sl, "Tomorrow — Beach Day! 🏖️ We'll make new friends!",
    Inches(1.0), Inches(5.9), Inches(11.5), Inches(0.5), sz=22, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
snum(sl, 20)


# Save
output = "/home/chenbohan/Documents/ppt/U2-Lesson1-GetReady.pptx"
prs.save(output)
print(f"PPT saved: {output}")
print(f"Total slides: {len(prs.slides)}")
