"""Build the AI Study Slide Deck (PPTX)."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

OUT = "/sessions/sharp-fervent-galileo/mnt/outputs/AI-Study-Slides.pptx"

# Palette — "Midnight Executive"
NAVY = RGBColor(0x0F, 0x1F, 0x4D)
NAVY_DARK = RGBColor(0x07, 0x12, 0x35)
BLUE = RGBColor(0x3B, 0x6F, 0xFF)
LIGHT_BLUE = RGBColor(0xC9, 0xD8, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
OFFWHITE = RGBColor(0xEA, 0xEE, 0xFF)
GRAY = RGBColor(0x8A, 0x95, 0xC2)
ACCENT = RGBColor(0xFF, 0xB4, 0x3A)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
SW = prs.slide_width
SH = prs.slide_height

def add_slide_bg(slide, color):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    bg.line.fill.background()
    return bg

def add_text(slide, text, left, top, width, height, font_size=18, color=WHITE,
             bold=False, italic=False, align=PP_ALIGN.LEFT, font="Calibri", anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font
    return tb

def add_bullets(slide, items, left, top, width, height, font_size=15, color=OFFWHITE, font="Calibri"):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(8)
        run = p.add_run()
        run.text = f"●  {item}"
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
        run.font.name = font
    return tb

def add_pill(slide, text, left, top, fill=BLUE, color=WHITE, font_size=11):
    width = Inches(2)
    height = Inches(0.35)
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    pill.adjustments[0] = 0.5
    pill.fill.solid()
    pill.fill.fore_color.rgb = fill
    pill.line.fill.background()
    tf = pill.text_frame
    tf.margin_left = Inches(0.1)
    tf.margin_right = Inches(0.1)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.size = Pt(font_size)
    r.font.color.rgb = color
    r.font.bold = True
    r.font.name = "Calibri"
    return pill

def section_title_slide(title, subtitle, num):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_bg(slide, NAVY_DARK)
    # accent left bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.3), SH)
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT
    bar.line.fill.background()
    # Number
    add_text(slide, f"Pillar {num}", Inches(1), Inches(2.2), Inches(11), Inches(0.6),
             font_size=22, color=ACCENT, bold=True, font="Calibri")
    # Title
    add_text(slide, title, Inches(1), Inches(2.9), Inches(11), Inches(1.6),
             font_size=54, color=WHITE, bold=True, font="Calibri")
    # Subtitle
    add_text(slide, subtitle, Inches(1), Inches(4.6), Inches(11), Inches(1),
             font_size=20, color=LIGHT_BLUE, italic=True, font="Calibri")
    return slide

def content_slide(title, sections):
    """sections = list of (header, [bullets])"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_bg(slide, NAVY)
    # Title
    add_text(slide, title, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
             font_size=32, color=WHITE, bold=True, font="Calibri")
    # underline
    ul = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.15), Inches(1.4), Inches(0.06))
    ul.fill.solid()
    ul.fill.fore_color.rgb = ACCENT
    ul.line.fill.background()

    # Two-column layout
    col_w = Inches(5.9)
    left_x = Inches(0.6)
    right_x = Inches(6.85)
    y_start = Inches(1.55)
    n = len(sections)
    if n <= 2:
        positions = [(left_x, y_start), (right_x, y_start)]
    elif n == 3:
        positions = [(left_x, y_start), (right_x, y_start), (left_x, Inches(4.4))]
    else:
        positions = [(left_x, y_start), (right_x, y_start), (left_x, Inches(4.4)), (right_x, Inches(4.4))]

    h_each = Inches(2.5) if n > 2 else Inches(5.4)

    for i, (header, items) in enumerate(sections):
        if i >= len(positions):
            break
        x, y = positions[i]
        # Header card
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, col_w, Inches(0.42))
        card.fill.solid()
        card.fill.fore_color.rgb = BLUE
        card.line.fill.background()
        tf = card.text_frame
        tf.margin_left = Inches(0.18)
        tf.margin_right = Inches(0.1)
        tf.margin_top = Inches(0.05)
        tf.margin_bottom = Inches(0.05)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = header
        r.font.size = Pt(15)
        r.font.color.rgb = WHITE
        r.font.bold = True
        r.font.name = "Calibri"

        # Bullets
        add_bullets(slide, items, x, y + Inches(0.55), col_w, h_each - Inches(0.55),
                    font_size=13, color=OFFWHITE)
    return slide

def callout_slide(title, big_text, footer):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_bg(slide, NAVY)
    add_text(slide, title, Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
             font_size=28, color=WHITE, bold=True, font="Calibri")
    ul = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.1), Inches(1.4), Inches(0.06))
    ul.fill.solid(); ul.fill.fore_color.rgb = ACCENT; ul.line.fill.background()

    # Centered big quote-like card
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                  Inches(1.5), Inches(2), Inches(10.3), Inches(3.6))
    card.adjustments[0] = 0.04
    card.fill.solid(); card.fill.fore_color.rgb = NAVY_DARK
    card.line.color.rgb = BLUE
    card.line.width = Pt(1.5)
    tf = card.text_frame
    tf.margin_left = Inches(0.45); tf.margin_right = Inches(0.45)
    tf.margin_top = Inches(0.4); tf.margin_bottom = Inches(0.4)
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = big_text
    r.font.size = Pt(24)
    r.font.color.rgb = WHITE
    r.font.name = "Calibri"
    r.font.italic = True

    add_text(slide, footer, Inches(1.5), Inches(5.8), Inches(10.3), Inches(0.5),
             font_size=14, color=ACCENT, align=PP_ALIGN.CENTER, font="Calibri", italic=True)
    return slide

# ============ COVER SLIDE ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_slide_bg(slide, NAVY_DARK)
# big accent bar
bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(3.4), SW, Inches(0.08))
bar.fill.solid(); bar.fill.fore_color.rgb = ACCENT; bar.line.fill.background()

add_text(slide, "AI Proficiency", Inches(0.8), Inches(1.6), Inches(11.7), Inches(1.2),
         font_size=64, color=WHITE, bold=True, font="Calibri")
add_text(slide, "Study Slides", Inches(0.8), Inches(2.5), Inches(11.7), Inches(1),
         font_size=44, color=ACCENT, bold=True, font="Calibri")
add_text(slide, "A 30-minute visual tour of the 11 pillars of modern AI.",
         Inches(0.8), Inches(3.7), Inches(11.7), Inches(0.7),
         font_size=20, color=LIGHT_BLUE, italic=True, font="Calibri")
add_text(slide, "Designed to prepare you for the 100-question AI proficiency exam.",
         Inches(0.8), Inches(4.3), Inches(11.7), Inches(0.6),
         font_size=16, color=GRAY, font="Calibri")

# ============ AGENDA SLIDE ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_slide_bg(slide, NAVY)
add_text(slide, "The 11 Pillars", Inches(0.6), Inches(0.4), Inches(12), Inches(0.8),
         font_size=32, color=WHITE, bold=True, font="Calibri")
ul = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.15), Inches(1.4), Inches(0.06))
ul.fill.solid(); ul.fill.fore_color.rgb = ACCENT; ul.line.fill.background()

# Two columns of pillars
pillars_left = ["1.  AI History & Landscape","2.  ML Fundamentals","3.  Deep Learning","4.  NLP","5.  Computer Vision","6.  Generative AI & LLMs"]
pillars_right = ["7.  Prompt Engineering","8.  AI Agents","9.  Reinforcement Learning","10. MLOps & Deployment","11. AI Ethics & Safety","        + Final review"]

add_bullets(slide, pillars_left, Inches(0.8), Inches(1.7), Inches(5.8), Inches(5), font_size=20)
add_bullets(slide, pillars_right, Inches(7), Inches(1.7), Inches(5.8), Inches(5), font_size=20)

# ============ PILLAR 1: HISTORY ============
section_title_slide("AI History & Landscape", "Where AI came from and how we got here.", 1)

content_slide("1 · AI History — Key milestones", [
    ("Foundational era",[
        "1950 — Turing Test proposed.",
        "1956 — Dartmouth Conference; term 'AI' coined.",
        "1970s & 80s — Two AI winters.",
    ]),
    ("Modern era",[
        "1997 — Deep Blue beats Kasparov (chess).",
        "2012 — AlexNet wins ImageNet.",
        "2016 — AlphaGo defeats Lee Sedol (Go).",
        "2017 — 'Attention is All You Need' (Transformer).",
        "2020 — GPT-3.  2022 — ChatGPT.  2024 — MCP, EU AI Act.",
    ]),
    ("Symbolic vs Connectionist",[
        "Symbolic: rules and logic (GOFAI).",
        "Connectionist: networks that learn from data.",
        "Today's wave is connectionist (deep learning).",
    ]),
    ("Key takeaway",[
        "AI is ~70 years old.",
        "Progress comes in waves with winters between.",
        "Modern boom started in 2012 with deep learning.",
    ]),
])

# ============ PILLAR 2: ML FUNDAMENTALS ============
section_title_slide("Machine Learning Fundamentals", "The engine room of every AI system.", 2)

content_slide("2 · Three flavors of learning", [
    ("Supervised",[
        "Labeled examples (input + correct answer).",
        "Classification & regression.",
        "Like studying with an answer key.",
    ]),
    ("Unsupervised",[
        "No labels — find structure.",
        "Clustering, dimensionality reduction.",
        "Like sorting socks blind.",
    ]),
    ("Reinforcement",[
        "Trial and error with rewards.",
        "Games, robotics, RLHF.",
        "Like training a dog with treats.",
    ]),
    ("Self-supervised",[
        "Data creates its own labels.",
        "Predict next word, mask & recover.",
        "Powers all modern LLMs.",
    ]),
])

content_slide("2 · The traps + the antidotes", [
    ("Overfitting",[
        "Memorizes training data.",
        "Fails on new data.",
        "Big gap: train >> test.",
    ]),
    ("Underfitting",[
        "Model too simple.",
        "Misses patterns.",
        "Both train & test scores low.",
    ]),
    ("Antidotes",[
        "More data; augmentation.",
        "Regularization: L1, L2, dropout, early stopping.",
        "Cross-validation.",
        "Simpler model.",
    ]),
    ("Metrics matter",[
        "Accuracy lies on imbalanced data.",
        "Use precision, recall, F1.",
        "AUC-ROC / AUC-PR for ranking.",
    ]),
])

# ============ PILLAR 3: DEEP LEARNING ============
section_title_slide("Deep Learning", "Neural networks at scale.", 3)

content_slide("3 · The neural network toolkit", [
    ("Basics",[
        "Layers of weighted units + activations.",
        "Non-linearity is essential (ReLU, GELU).",
        "Backpropagation computes gradients.",
        "Adam is the go-to optimizer.",
    ]),
    ("Architectures",[
        "MLP — basic.",
        "CNN — vision.",
        "RNN/LSTM — sequences (older).",
        "Transformer — modern default.",
        "GAN / Diffusion — generation.",
    ]),
    ("Pitfalls",[
        "Vanishing gradients → ReLU, BatchNorm, residual.",
        "Overfitting → dropout, weight decay.",
        "Exploding gradients → clip.",
    ]),
    ("Practical tricks",[
        "Transfer learning.",
        "Fine-tuning + LoRA.",
        "Quantization for deployment.",
        "Distillation for compact models.",
    ]),
])

# ============ PILLAR 4: NLP ============
section_title_slide("Natural Language Processing", "Teaching machines to read & write.", 4)

content_slide("4 · NLP essentials", [
    ("Core concepts",[
        "Tokens — subword chunks (BPE, WordPiece).",
        "Embeddings — dense vectors with meaning.",
        "Self-attention — O(n²) in sequence length.",
        "Contextual >> static embeddings.",
    ]),
    ("Tasks",[
        "Classification, NER, translation.",
        "Summarization, QA, generation.",
    ]),
    ("Model families",[
        "Encoder (BERT): understanding.",
        "Decoder (GPT): generation.",
        "Encoder-Decoder (T5): translation.",
    ]),
    ("Mental model",[
        "Word2Vec: same vector for 'bank' (river vs money).",
        "BERT/GPT: different vector by context.",
        "That's the whole revolution in one line.",
    ]),
])

# ============ PILLAR 5: VISION ============
section_title_slide("Computer Vision", "Teaching machines to see.", 5)

content_slide("5 · Computer vision essentials", [
    ("Core operations",[
        "Convolution — local pattern detector.",
        "Pooling — downsampling.",
        "Augmentation — flips, crops, jitter.",
    ]),
    ("Vision tasks",[
        "Classification: what is it?",
        "Detection: what + where? (boxes)",
        "Segmentation: pixel-level labels.",
        "Generation: create from text.",
        "OCR: text from images.",
    ]),
    ("Architectures",[
        "Classic CNNs: AlexNet → VGG → ResNet.",
        "U-Net for segmentation.",
        "YOLO for real-time detection.",
        "ViT — images as token sequences.",
    ]),
    ("Practical note",[
        "ImageNet pretraining → good baseline.",
        "Domain matters (medical, satellite differ).",
        "Augmentation is cheap & effective.",
    ]),
])

# ============ PILLAR 6: GenAI & LLMs ============
section_title_slide("Generative AI & LLMs", "The current wave.", 6)

content_slide("6 · How modern LLMs are made", [
    ("1. Pre-training",[
        "Predict next token on huge corpora.",
        "Learns language + world knowledge.",
        "Very expensive — done rarely.",
    ]),
    ("2. Instruction tuning",[
        "Fine-tune on instruction-response pairs.",
        "Model learns to follow directions.",
    ]),
    ("3. Alignment",[
        "RLHF — human feedback → reward model → RL.",
        "Constitutional AI — principle-driven self-critique.",
        "Makes it helpful, harmless, honest.",
    ]),
    ("Sampling dials",[
        "Temperature — randomness.",
        "Top-k / Top-p — limit choices.",
        "Context window — token budget.",
    ]),
])

content_slide("6 · LLM techniques you must know", [
    ("Hallucination control",[
        "RAG — retrieve & ground in real docs.",
        "Lower temperature for facts.",
        "Ask for citations (with RAG only!).",
    ]),
    ("Cost & speed",[
        "Quantization — 16-bit → 4-bit.",
        "Distillation — small student, big teacher.",
        "MoE — sparse experts.",
    ]),
    ("Customization",[
        "Fine-tuning — full retrain.",
        "LoRA — efficient fine-tune.",
        "Few-shot — examples in prompt.",
    ]),
    ("Beyond text",[
        "Multimodal — text+image+audio+video.",
        "Diffusion — noise → image (DALL-E, SD, Sora).",
    ]),
])

# ============ PILLAR 7: PROMPT ENGINEERING ============
section_title_slide("Prompt Engineering", "How to talk to LLMs well.", 7)

content_slide("7 · Prompting strategies", [
    ("Shot counting",[
        "Zero-shot: no examples.",
        "One-shot: 1 example.",
        "Few-shot: several examples.",
    ]),
    ("Reasoning prompts",[
        "Chain-of-Thought: 'think step by step'.",
        "Self-consistency: sample & vote.",
        "Tree of thought: branch & evaluate.",
    ]),
    ("Structure",[
        "System prompt sets role + rules.",
        "Role + Task + Context + Format + Tone.",
        "Be explicit about output format.",
    ]),
    ("Security",[
        "Prompt injection: untrusted input overrides rules.",
        "Separate trusted vs untrusted content.",
        "Use models trained against injection.",
    ]),
])

callout_slide(
    "7 · Bad vs better prompt",
    '"Tell me about AI."   →   "You are an AI tutor. Explain supervised, unsupervised, and RL to a non-technical PM. One example each. Three short paragraphs. Under 200 words."',
    "Specify ROLE · TASK · AUDIENCE · FORMAT · LENGTH"
)

# ============ PILLAR 8: AGENTS ============
section_title_slide("AI Agents", "LLMs that take actions.", 8)

content_slide("8 · Agent building blocks", [
    ("The stack",[
        "Reasoning engine (LLM).",
        "Tools / APIs (search, code, email).",
        "Memory (short + long term).",
        "Planner.",
    ]),
    ("Patterns",[
        "ReAct — Thought → Action → Observation.",
        "Function calling — structured JSON.",
        "MCP — open tool protocol (Anthropic '24).",
        "Multi-agent — specialized roles.",
    ]),
    ("Watch out",[
        "Destructive actions need human approval.",
        "Tools fail — handle errors.",
        "Loops on flaky APIs.",
        "Evaluation is HARD.",
    ]),
    ("Mental model",[
        "Chatbot = librarian who answers.",
        "Agent = intern who does the work.",
    ]),
])

# ============ PILLAR 9: RL ============
section_title_slide("Reinforcement Learning", "Learn by trial, error, and reward.", 9)

content_slide("9 · RL essentials", [
    ("The loop",[
        "State → Action → Reward → New state.",
        "Goal: policy that maximizes long-term reward.",
        "Markov Decision Process (MDP) framework.",
    ]),
    ("Vocabulary",[
        "Agent, environment, state, action.",
        "Reward, policy, value function.",
        "Episode = one start-to-finish run.",
    ]),
    ("Algorithms",[
        "Q-learning (model-free).",
        "DQN — Q-learning + deep nets.",
        "Policy gradient: REINFORCE, A2C, PPO.",
        "PPO is used in RLHF.",
    ]),
    ("Pitfalls",[
        "Exploration vs exploitation.",
        "Reward hacking.",
        "Sparse rewards.",
        "Sample inefficiency.",
    ]),
])

# ============ PILLAR 10: MLOPS ============
section_title_slide("MLOps & Deployment", "Ship ML and keep it working.", 10)

content_slide("10 · MLOps essentials", [
    ("The lifecycle",[
        "Data → features → model.",
        "Deploy → monitor → retrain.",
        "Versioning across all of it.",
    ]),
    ("Deployment patterns",[
        "Online API / Batch / Edge.",
        "Shadow → Canary → Full rollout.",
        "A/B testing for real-world impact.",
    ]),
    ("Drift",[
        "Data drift — input distribution changes.",
        "Concept drift — input→target relationship changes.",
        "Both cause silent failures.",
    ]),
    ("Common bugs",[
        "Train-serving skew (different feature pipelines).",
        "Missing monitoring.",
        "No rollback plan.",
    ]),
])

# ============ PILLAR 11: ETHICS ============
section_title_slide("AI Ethics & Safety", "Building AI that's fair and safe.", 11)

content_slide("11 · Ethics & safety essentials", [
    ("Bias sources",[
        "Unrepresentative training data.",
        "Biased labels.",
        "Sampling bias.",
        "Feature proxies (zip → race).",
    ]),
    ("Safety concerns",[
        "Alignment — do what we mean.",
        "Reward hacking, specification gaming.",
        "Jailbreaking, prompt injection.",
        "Deepfakes, misuse.",
    ]),
    ("Tools",[
        "SHAP / LIME for explainability.",
        "Red teaming.",
        "Differential privacy.",
        "Model cards.",
    ]),
    ("Regulation",[
        "EU AI Act — risk tiers.",
        "GDPR — data + explanation.",
        "Sector rules: HIPAA, FCRA.",
    ]),
])

# ============ STUDY TIPS / WRAP ============
content_slide("How to study these materials", [
    ("Recommended order",[
        "1. Read the Study Guide.",
        "2. Look up tricky terms in the Glossary.",
        "3. Practice with the Flashcards.",
        "4. Do the 50 Practice Questions.",
        "5. Take the 100-Question Exam.",
        "6. Review weak topics.",
    ]),
    ("Active recall beats re-reading",[
        "Explain concepts out loud.",
        "Mix topics during practice.",
        "Re-explain after every wrong answer.",
    ]),
    ("Notebook LM upload",[
        "Use Study Guide + Glossary + Practice Qs.",
        "Ask: 'quiz me on X', 'compare Y vs Z'.",
        "Generate audio overviews for commute listening.",
    ]),
    ("Mindset",[
        "Goal: explain anything in one paragraph.",
        "Don't memorize — understand the why.",
        "Iterate: weak topic → study → re-test.",
    ]),
])

callout_slide(
    "You've got this",
    "AI is a 70-year-old field with a new chapter being written every month. The fundamentals don't change as fast as the headlines.",
    "Study smart · Build something · Have fun"
)

prs.save(OUT)
print(f"Saved: {OUT}")
print(f"Slides: {len(prs.slides)}")
