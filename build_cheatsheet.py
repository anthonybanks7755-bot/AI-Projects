"""Build the AI Cheat Sheet PDF — one page per pillar."""
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib.colors import HexColor, white, black
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, PageBreak,
                                 Table, TableStyle, KeepTogether)
from reportlab.lib.enums import TA_CENTER, TA_LEFT

OUT = "/sessions/sharp-fervent-galileo/mnt/outputs/AI-Cheat-Sheet.pdf"

NAVY = HexColor("#1E40AF")
BLUE = HexColor("#3B82F6")
LIGHT_BLUE = HexColor("#DBEAFE")
DARK = HexColor("#1F2937")
GRAY = HexColor("#6B7280")
LIGHT_GRAY = HexColor("#F3F4F6")
ACCENT = HexColor("#F59E0B")

styles = getSampleStyleSheet()

# Custom styles
title_style = ParagraphStyle('title', parent=styles['Title'], fontSize=28, textColor=NAVY,
                             alignment=TA_CENTER, spaceAfter=8, fontName='Helvetica-Bold')
subtitle_style = ParagraphStyle('subtitle', parent=styles['Normal'], fontSize=12, textColor=GRAY,
                                alignment=TA_CENTER, spaceAfter=24, fontName='Helvetica-Oblique')
chapter_style = ParagraphStyle('chapter', parent=styles['Heading1'], fontSize=22, textColor=NAVY,
                               fontName='Helvetica-Bold', spaceAfter=4, spaceBefore=0)
chaptersub_style = ParagraphStyle('chaptersub', parent=styles['Normal'], fontSize=10, textColor=GRAY,
                                  fontName='Helvetica-Oblique', spaceAfter=14)
section_style = ParagraphStyle('section', parent=styles['Heading2'], fontSize=12, textColor=BLUE,
                               fontName='Helvetica-Bold', spaceAfter=4, spaceBefore=10)
bullet_style = ParagraphStyle('bullet', parent=styles['Normal'], fontSize=10, textColor=DARK,
                              leading=14, leftIndent=14, bulletIndent=0)
small_style = ParagraphStyle('small', parent=styles['Normal'], fontSize=9, textColor=GRAY,
                             leading=12)

def section(title, items, story):
    story.append(Paragraph(title, section_style))
    for it in items:
        story.append(Paragraph(f"• {it}", bullet_style))

def callout(label, text, story, color=ACCENT):
    style_box = ParagraphStyle('callout', parent=styles['Normal'], fontSize=9.5,
                               textColor=DARK, leading=13, leftIndent=8, rightIndent=8,
                               spaceBefore=8, spaceAfter=8)
    tbl = Table([[Paragraph(f"<b><font color='#1E40AF'>{label}:</font></b> {text}", style_box)]],
                colWidths=[6.5*inch])
    tbl.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), LIGHT_BLUE),
        ('LEFTPADDING', (0,0), (-1,-1), 10),
        ('RIGHTPADDING', (0,0), (-1,-1), 10),
        ('TOPPADDING', (0,0), (-1,-1), 8),
        ('BOTTOMPADDING', (0,0), (-1,-1), 8),
        ('BOX', (0,0), (-1,-1), 1, BLUE),
    ]))
    story.append(tbl)

doc = SimpleDocTemplate(OUT, pagesize=letter,
                        topMargin=0.6*inch, bottomMargin=0.6*inch,
                        leftMargin=0.75*inch, rightMargin=0.75*inch)
story = []

# ========= COVER =========
story.append(Spacer(1, 1.5*inch))
story.append(Paragraph("AI Proficiency", title_style))
story.append(Paragraph("Cheat Sheet", title_style))
story.append(Spacer(1, 0.2*inch))
story.append(Paragraph("Quick reference for the 11 pillars of modern AI", subtitle_style))
story.append(Spacer(1, 0.5*inch))

# Index table
toc_data = [
    ["1", "AI History & Landscape"],
    ["2", "ML Fundamentals"],
    ["3", "Deep Learning"],
    ["4", "Natural Language Processing (NLP)"],
    ["5", "Computer Vision"],
    ["6", "Generative AI & LLMs"],
    ["7", "Prompt Engineering"],
    ["8", "AI Agents"],
    ["9", "Reinforcement Learning"],
    ["10", "MLOps & Deployment"],
    ["11", "AI Ethics & Safety"],
]
tbl = Table(toc_data, colWidths=[0.4*inch, 4*inch])
tbl.setStyle(TableStyle([
    ('TEXTCOLOR', (0,0), (0,-1), BLUE),
    ('TEXTCOLOR', (1,0), (1,-1), DARK),
    ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
    ('FONTSIZE', (0,0), (-1,-1), 11),
    ('FONTNAME', (0,0), (0,-1), 'Helvetica-Bold'),
    ('LEFTPADDING', (0,0), (-1,-1), 12),
    ('RIGHTPADDING', (0,0), (-1,-1), 12),
    ('TOPPADDING', (0,0), (-1,-1), 6),
    ('BOTTOMPADDING', (0,0), (-1,-1), 6),
    ('LINEBELOW', (0,0), (-1,-1), 0.5, HexColor("#E5E7EB")),
    ('ALIGN', (0,0), (-1,-1), 'LEFT'),
]))
# center the table on the page
center_tbl = Table([[tbl]], colWidths=[7*inch])
center_tbl.setStyle(TableStyle([('ALIGN', (0,0), (-1,-1), 'CENTER')]))
story.append(center_tbl)

story.append(PageBreak())

# ========= PILLAR 1: HISTORY =========
story.append(Paragraph("1 · AI History & Landscape", chapter_style))
story.append(Paragraph("Where AI came from and the milestones that shaped it.", chaptersub_style))
section("Key terms", [
    "<b>AI:</b> systems that perform tasks needing human-like intelligence.",
    "<b>Symbolic AI:</b> rule-based, hand-coded logic (1950s–80s).",
    "<b>Connectionist AI:</b> learning from data via neural networks (today).",
    "<b>AI Winter:</b> a period of reduced funding after over-hype.",
], story)
section("Milestones", [
    "1950 — Turing Test proposed.",
    "1956 — Dartmouth Conference; term 'AI' coined (McCarthy).",
    "1997 — Deep Blue beats Kasparov at chess.",
    "2012 — AlexNet wins ImageNet; deep-learning boom starts.",
    "2016 — AlphaGo defeats Lee Sedol.",
    "2017 — Transformer paper published (Google).",
    "2020 — GPT-3 released.",
    "2022–23 — ChatGPT goes mainstream.",
    "2024 — MCP launched; EU AI Act enacted.",
], story)
callout("Remember", "Modern AI is the latest wave in a 70-year field — not a brand-new invention.", story)
section("Don't confuse", [
    "Deep Blue (chess, 1997) vs AlphaGo (Go, 2016).",
    "Turing Test (1950) is a thought experiment, not a benchmark.",
], story)
story.append(PageBreak())

# ========= PILLAR 2: ML FUNDAMENTALS =========
story.append(Paragraph("2 · ML Fundamentals", chapter_style))
story.append(Paragraph("The vocabulary every ML practitioner needs.", chaptersub_style))
section("Three flavors of learning", [
    "<b>Supervised:</b> labeled examples (classification, regression).",
    "<b>Unsupervised:</b> no labels — clustering, dimensionality reduction.",
    "<b>Reinforcement:</b> learn by rewards through interaction.",
    "<b>Self-supervised:</b> data creates its own labels (LLMs use this).",
], story)
section("The big traps", [
    "<b>Overfitting:</b> memorizes train data, fails on new data.",
    "<b>Underfitting:</b> too simple to capture the pattern.",
    "<b>Bias-variance tradeoff:</b> simple = high bias; complex = high variance.",
    "<b>Data leakage:</b> 'future' info sneaks into training features.",
], story)
section("Metrics cheat sheet", [
    "<b>Accuracy:</b> % correct (misleading on imbalanced data).",
    "<b>Precision:</b> of items you flagged, % correct.",
    "<b>Recall:</b> of true positives, % caught.",
    "<b>F1:</b> harmonic mean of precision and recall.",
    "<b>AUC-ROC / AUC-PR:</b> robust ranking metrics.",
], story)
section("Antidotes to overfitting", [
    "More data; data augmentation.",
    "Regularization (L1, L2, dropout, early stopping).",
    "Cross-validation for honest evaluation.",
    "Simpler model or fewer features.",
], story)
callout("Watch out", "On a 99/1 imbalanced dataset, you can hit 99% accuracy by always predicting the majority class. Always look at precision and recall.", story)
story.append(PageBreak())

# ========= PILLAR 3: DEEP LEARNING =========
story.append(Paragraph("3 · Deep Learning", chapter_style))
story.append(Paragraph("Neural networks at scale, the engine of modern AI.", chaptersub_style))
section("The basics", [
    "<b>Neural network:</b> layers of weighted units + activations.",
    "<b>Activation:</b> non-linear function (ReLU, GELU, sigmoid).",
    "<b>Backpropagation:</b> compute gradients via chain rule.",
    "<b>Optimizer:</b> SGD, Adam, etc. — updates weights.",
    "<b>Learning rate:</b> step size; the #1 hyperparameter to tune.",
], story)
section("Architectures to know", [
    "<b>MLP:</b> basic fully-connected layers.",
    "<b>CNN:</b> convolutions for images.",
    "<b>RNN / LSTM:</b> sequences (mostly replaced by Transformers).",
    "<b>Transformer:</b> self-attention; powers modern AI.",
    "<b>Autoencoder:</b> compress → reconstruct.",
    "<b>GAN:</b> generator vs discriminator.",
    "<b>Diffusion:</b> noise → image (Stable Diffusion).",
], story)
section("Common problems", [
    "<b>Vanishing gradients:</b> fixed by ReLU, BatchNorm, residual connections.",
    "<b>Overfitting:</b> use dropout, weight decay, augmentation.",
    "<b>Exploding gradients:</b> use clipping.",
], story)
section("Practical tricks", [
    "<b>Transfer learning:</b> pre-trained → fine-tune.",
    "<b>LoRA:</b> efficient fine-tuning with small added matrices.",
    "<b>Quantization:</b> shrink weights to lower precision.",
], story)
story.append(PageBreak())

# ========= PILLAR 4: NLP =========
story.append(Paragraph("4 · Natural Language Processing", chapter_style))
story.append(Paragraph("How machines read and write language.", chaptersub_style))
section("Core concepts", [
    "<b>Token:</b> basic text unit (often a subword).",
    "<b>Tokenization:</b> BPE, WordPiece, SentencePiece.",
    "<b>Embedding:</b> dense vector for a token (meaning ≈ position).",
    "<b>Static vs contextual:</b> Word2Vec (fixed) vs BERT/GPT (context-aware).",
    "<b>Self-attention:</b> O(n²) — why long context is expensive.",
], story)
section("Common tasks", [
    "Classification (spam, sentiment).",
    "Named entity recognition (NER).",
    "Machine translation.",
    "Summarization.",
    "Question answering.",
    "Text generation.",
], story)
section("Model families", [
    "<b>Encoder-only (BERT-like):</b> understanding tasks. Masked LM objective.",
    "<b>Decoder-only (GPT-like):</b> generation. Next-token prediction.",
    "<b>Encoder-decoder (T5, BART):</b> translation, summarization.",
], story)
callout("Why context matters", "'I went to the bank' could mean a river or a financial institution. Contextual embeddings handle this; static embeddings cannot.", story)
story.append(PageBreak())

# ========= PILLAR 5: VISION =========
story.append(Paragraph("5 · Computer Vision", chapter_style))
story.append(Paragraph("Teaching machines to see.", chaptersub_style))
section("Core operations", [
    "<b>Convolution:</b> small filter sliding across an image.",
    "<b>Pooling:</b> downsampling (max, average).",
    "<b>Augmentation:</b> flips, crops, color jitter for robustness.",
], story)
section("Vision tasks", [
    "<b>Classification:</b> 'what is this image?'",
    "<b>Object detection:</b> 'what + where?' (bounding boxes).",
    "<b>Semantic segmentation:</b> pixel-level class labels.",
    "<b>Instance segmentation:</b> + distinguishes individual objects.",
    "<b>Generation:</b> create images (diffusion, GAN).",
    "<b>OCR:</b> read text from images.",
], story)
section("Famous architectures", [
    "<b>AlexNet</b> (2012), <b>VGG, GoogLeNet, ResNet:</b> classic CNNs.",
    "<b>U-Net:</b> segmentation (esp. medical).",
    "<b>YOLO / Faster R-CNN:</b> detection.",
    "<b>Vision Transformer (ViT):</b> images as token sequences.",
], story)
callout("Transfer fact", "ImageNet pre-training transfers well to many tasks but often falls short for medical imaging or satellite images — domain matters.", story)
story.append(PageBreak())

# ========= PILLAR 6: GENAI & LLMs =========
story.append(Paragraph("6 · Generative AI & LLMs", chapter_style))
story.append(Paragraph("The current wave — text, image, audio, video, code.", chaptersub_style))
section("LLM training pipeline", [
    "<b>1. Pre-training:</b> predict next token on huge corpora.",
    "<b>2. Instruction tuning:</b> follow directions.",
    "<b>3. RLHF / Constitutional AI:</b> align with human values.",
], story)
section("Inference dials", [
    "<b>Temperature:</b> low = factual; high = creative.",
    "<b>Top-k / Top-p:</b> truncate unlikely tokens.",
    "<b>Context window:</b> max tokens in one call.",
], story)
section("Reduce hallucinations", [
    "<b>RAG:</b> retrieve docs and include in prompt.",
    "Lower temperature for factual tasks.",
    "Ask for citations (with RAG, not without!).",
    "Fine-tune on verified data.",
], story)
section("Optimization techniques", [
    "<b>MoE:</b> sparse experts — big total params, similar compute.",
    "<b>Quantization:</b> 16-bit → 8-bit / 4-bit.",
    "<b>Distillation:</b> small student mimics big teacher.",
    "<b>LoRA:</b> efficient fine-tuning.",
], story)
section("Diffusion models", [
    "Start from noise → denoise step-by-step.",
    "Powers Stable Diffusion, DALL-E 3, Midjourney, Sora.",
], story)
story.append(PageBreak())

# ========= PILLAR 7: PROMPT ENGINEERING =========
story.append(Paragraph("7 · Prompt Engineering", chapter_style))
story.append(Paragraph("How to talk to LLMs effectively.", chaptersub_style))
section("Strategies", [
    "<b>Zero-shot:</b> instruction only.",
    "<b>Few-shot:</b> a few examples teach the pattern.",
    "<b>Chain-of-Thought (CoT):</b> 'let's think step by step.'",
    "<b>Self-consistency:</b> sample multiple CoT, vote.",
    "<b>Role prompting:</b> 'you are an expert tutor…'",
], story)
section("Good prompt skeleton", [
    "<b>Role:</b> who the model should be.",
    "<b>Task:</b> exactly what to do.",
    "<b>Context:</b> audience, constraints, background.",
    "<b>Examples:</b> few-shot if needed.",
    "<b>Output format:</b> JSON, bullets, length, tone.",
], story)
section("Be aware of", [
    "<b>Prompt injection:</b> untrusted input overrides your rules.",
    "<b>System vs user prompt:</b> system has higher priority.",
    "<b>Asking for citations</b> without RAG → invented citations.",
], story)
callout("Cheat", "'You are X. Do Y. For audience Z. Output as W. Keep it under N tokens.' That single sentence beats vague prompts 90% of the time.", story)
story.append(PageBreak())

# ========= PILLAR 8: AGENTS =========
story.append(Paragraph("8 · AI Agents", chapter_style))
story.append(Paragraph("LLMs that take actions in the world.", chaptersub_style))
section("Building blocks", [
    "<b>Reasoning engine:</b> usually an LLM.",
    "<b>Tools / APIs:</b> what it can do (search, code, email).",
    "<b>Memory:</b> short-term (context) + long-term (vector DB).",
    "<b>Planner:</b> breaks goal into steps.",
], story)
section("Patterns", [
    "<b>ReAct:</b> Thought → Action → Observation, loop.",
    "<b>Function calling:</b> LLM returns structured JSON.",
    "<b>MCP:</b> open protocol for tool integration (Anthropic, 2024).",
    "<b>Multi-agent:</b> specialized agents collaborate.",
], story)
section("Watch out for", [
    "Destructive actions (deletes, payments) without human approval.",
    "Infinite loops on flaky APIs.",
    "Evaluation is hard — need task + trace metrics.",
    "Tool errors can cascade.",
], story)
callout("Mental model", "A chatbot answers questions. An agent does work — it can use tools, take steps, and reach a goal.", story)
story.append(PageBreak())

# ========= PILLAR 9: RL =========
story.append(Paragraph("9 · Reinforcement Learning", chapter_style))
story.append(Paragraph("Learning by trial, error, and reward.", chaptersub_style))
section("Core loop", [
    "Observe <b>state</b> → choose <b>action</b> → get <b>reward</b> → new state.",
    "Goal: learn <b>policy</b> that maximizes long-term reward.",
], story)
section("Vocabulary", [
    "<b>Agent</b>, <b>environment</b>, <b>state</b>, <b>action</b>, <b>reward</b>, <b>policy</b>.",
    "<b>Value function:</b> expected future reward.",
    "<b>Episode:</b> one start-to-finish run.",
    "<b>MDP:</b> the math framework (Markov property).",
], story)
section("Key algorithms", [
    "<b>Q-learning:</b> learn Q(s, a); model-free.",
    "<b>DQN:</b> deep neural net for Q. Played Atari from pixels.",
    "<b>Policy gradient (REINFORCE, PPO):</b> learn policy directly.",
    "<b>PPO:</b> used in RLHF for LLMs.",
], story)
section("Famous pitfalls", [
    "<b>Exploration vs exploitation</b> tradeoff (ε-greedy, UCB).",
    "<b>Reward hacking:</b> agent games the reward.",
    "<b>Sparse rewards:</b> hard to learn from.",
    "<b>Sample inefficiency:</b> RL is data-hungry.",
], story)
story.append(PageBreak())

# ========= PILLAR 10: MLOPS =========
story.append(Paragraph("10 · MLOps & Deployment", chapter_style))
story.append(Paragraph("Ship ML reliably and keep it working.", chaptersub_style))
section("The lifecycle", [
    "Data → features → model → deployment → monitoring → retrain.",
], story)
section("Versioning", [
    "Models, data, code, and prompts — all versioned together.",
    "Tools: MLflow, DVC, Weights & Biases.",
], story)
section("Drift", [
    "<b>Data drift:</b> input distribution changes.",
    "<b>Concept drift:</b> input → target relationship changes.",
    "Both silently degrade performance — monitor both.",
], story)
section("Deployment patterns", [
    "<b>Online:</b> real-time API.",
    "<b>Batch:</b> nightly processing.",
    "<b>Edge:</b> on device.",
    "<b>Shadow:</b> run new model in parallel; compare.",
    "<b>Canary / A-B:</b> roll out to a small % first.",
], story)
section("Common bugs", [
    "<b>Train-serving skew:</b> features computed differently in prod.",
    "Missing monitoring → silent failures.",
    "No rollback plan when things break.",
], story)
story.append(PageBreak())

# ========= PILLAR 11: ETHICS =========
story.append(Paragraph("11 · AI Ethics & Safety", chapter_style))
story.append(Paragraph("Building AI that's fair, safe, and accountable.", chaptersub_style))
section("Bias sources", [
    "Unrepresentative training data.",
    "Biased labels from annotators.",
    "Sampling bias.",
    "Features that proxy protected attributes (zip code → race).",
], story)
section("Fairness", [
    "Multiple, sometimes incompatible definitions.",
    "<b>Demographic parity</b>, <b>equal opportunity</b>, <b>predictive parity</b>.",
    "Choosing among them is itself an ethical decision.",
], story)
section("Safety topics", [
    "<b>Alignment:</b> do what we mean, not just what we said.",
    "<b>Reward hacking</b> / <b>specification gaming</b>.",
    "<b>Jailbreaking</b> & <b>prompt injection</b>.",
    "<b>Deepfakes</b>, misuse, deception.",
], story)
section("Tools & practices", [
    "<b>SHAP, LIME:</b> explainability methods.",
    "<b>Red teaming:</b> intentionally try to break the model.",
    "<b>Differential privacy:</b> protect training data.",
    "<b>Model cards:</b> documented capabilities & limits.",
], story)
section("Regulation snapshot", [
    "<b>EU AI Act (2024):</b> risk tiers (unacceptable / high / limited / minimal).",
    "<b>GDPR:</b> data protection + some 'right to explanation'.",
    "Sector-specific: HIPAA, FCRA, etc.",
], story)

# ========= STUDY TIPS PAGE =========
story.append(PageBreak())
story.append(Paragraph("Study tips for the exam", chapter_style))
story.append(Paragraph("How to use these materials together.", chaptersub_style))
section("Recommended order", [
    "1. Read the Study Guide once front-to-back.",
    "2. Use the Glossary for terms that didn't stick.",
    "3. Run through the Flashcards for active recall.",
    "4. Do the 50 Practice Questions.",
    "5. Take the 100-Question Exam.",
    "6. Review weak topics from the exam's per-topic breakdown.",
], story)
section("Active learning beats re-reading", [
    "Try to explain each concept out loud as if teaching a friend.",
    "Mix topics during practice (spaced + interleaved).",
    "After getting a question wrong, re-explain the concept in your own words.",
], story)
callout("Notebook LM tip", "Upload the Study Guide + Glossary + Practice Questions as sources. Then ask Notebook LM to quiz you, summarize a pillar, or compare two concepts.", story)

doc.build(story)
print(f"Saved: {OUT}")
