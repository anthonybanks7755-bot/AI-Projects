"""Build the comprehensive AI Study Guide DOCX."""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = "/sessions/sharp-fervent-galileo/mnt/outputs/AI-Study-Guide.docx"

doc = Document()

# Page setup
for section in doc.sections:
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

# Default styles
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)

def add_heading(text, level=1, color=None):
    h = doc.add_heading(text, level=level)
    if color:
        for run in h.runs:
            run.font.color.rgb = color
    return h

def add_para(text, bold=False, italic=False, size=11):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    return p

def add_bullets(items):
    for it in items:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(it)

def add_callout(label, text):
    p = doc.add_paragraph()
    r1 = p.add_run(f"💡 {label}: ")
    r1.bold = True
    r1.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    p.add_run(text)

# =============== COVER PAGE ===============
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = title.add_run("\n\nAI Proficiency\nStudy Guide")
r.bold = True
r.font.size = Pt(36)
r.font.color.rgb = RGBColor(0x1E, 0x40, 0xAF)

sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
sr = sub.add_run("\nA plain-English tour of the 11 pillars of Artificial Intelligence")
sr.italic = True
sr.font.size = Pt(14)
sr.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

sub2 = doc.add_paragraph()
sub2.alignment = WD_ALIGN_PARAGRAPH.CENTER
sr2 = sub2.add_run("\n\nDesigned to prepare you for the 100-question AI proficiency exam.\nBuilt for self-study and Notebook LM upload.")
sr2.font.size = Pt(11)
sr2.font.color.rgb = RGBColor(0x77, 0x77, 0x77)

doc.add_page_break()

# =============== HOW TO USE ===============
add_heading("How to use this guide", level=1)
add_para("This guide is built around 11 pillars of modern AI. Each chapter follows the same shape so you always know what to expect:")
add_bullets([
    "Why it matters — the 30-second pitch for the topic.",
    "Core concepts — the ideas you need, explained plainly with analogies.",
    "Real-world examples — where you'll meet this in the wild.",
    "Common pitfalls — the misunderstandings that trip people up.",
    "Self-check — questions to see if the concepts have stuck.",
])
add_para("")
add_callout("Tip", "Read one chapter, then take a break and try to explain the core idea out loud as if to a friend. If you can teach it, you know it.")
add_callout("Notebook LM tip", "Upload this guide as a source in Notebook LM, then ask it follow-up questions ('explain attention with a different analogy', 'quiz me on overfitting'). It becomes an interactive tutor.")

doc.add_page_break()

# =============== TABLE OF CONTENTS ===============
add_heading("Table of contents", level=1)
toc_items = [
    "1. AI History & Landscape",
    "2. Machine Learning Fundamentals",
    "3. Deep Learning",
    "4. Natural Language Processing (NLP)",
    "5. Computer Vision",
    "6. Generative AI & Large Language Models",
    "7. Prompt Engineering",
    "8. AI Agents",
    "9. Reinforcement Learning",
    "10. MLOps & Deployment",
    "11. AI Ethics & Safety",
    "12. Final review checklist",
]
for t in toc_items:
    p = doc.add_paragraph(t)
    p.runs[0].font.size = Pt(12)

doc.add_page_break()

# =============== CHAPTER 1: AI HISTORY ===============
add_heading("1. AI History & Landscape", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("Every concept in modern AI is the answer to some problem that came before. Knowing the history makes the rest of the field click into place — you stop seeing acronyms and start seeing a story.")

add_heading("Core concepts", level=2)

add_para("Artificial Intelligence (AI)", bold=True, size=12)
add_para("Computer systems that perform tasks usually associated with human intelligence — reasoning, perception, understanding language, learning. The term was coined by John McCarthy at the 1956 Dartmouth Conference, which is generally treated as the birth of AI as a field.")

add_para("The Turing Test (1950)", bold=True, size=12)
add_para("Alan Turing's thought experiment: if a person chatting with a machine can't reliably tell it's not human, the machine is intelligent in a meaningful sense. Notice this came six years before the term 'AI' even existed.")
add_callout("Analogy", "Think of the Turing Test like a blindfolded taste test — you're judging the system by what it does, not what's inside.")

add_para("Symbolic AI vs Connectionist AI", bold=True, size=12)
add_para("Two big philosophies have battled for decades. Symbolic AI ('Good Old-Fashioned AI' or GOFAI) uses explicit human-written rules and logic — think expert systems in the 1980s. Connectionist AI uses networks of simple units (neurons) that learn patterns from data. Today, connectionist approaches dominate; symbolic ideas occasionally make a comeback as 'neuro-symbolic' hybrids.")
add_callout("Analogy", "Symbolic AI is like writing a cookbook for every dish. Connectionist AI is like raising a chef who learned by tasting a million meals.")

add_para("AI Winters", bold=True, size=12)
add_para("Two major periods (1970s and late 1980s–90s) when AI funding and interest collapsed because hype outran results. The lesson: progress in AI has always been bumpy. Be skeptical of grand promises.")

add_para("Key milestones to remember", bold=True, size=12)
add_bullets([
    "1956 — Dartmouth Conference; term 'AI' coined.",
    "1997 — IBM's Deep Blue defeats chess champion Garry Kasparov.",
    "2012 — AlexNet wins ImageNet by a huge margin, launching the deep learning revolution.",
    "2016 — DeepMind's AlphaGo defeats Go world champion Lee Sedol.",
    "2017 — Google publishes 'Attention Is All You Need', introducing the Transformer.",
    "2020 — OpenAI releases GPT-3, beginning the modern LLM era.",
    "2022–2023 — ChatGPT brings LLMs to the public; explosive growth.",
    "2024 — Model Context Protocol (MCP) launched; EU AI Act enacted.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Confusing the Turing Test with a real benchmark — it's a thought experiment, not a leaderboard.",
    "Thinking 'AI' is one thing. It's a giant umbrella: ML, deep learning, expert systems, robotics, etc.",
    "Believing AI is brand-new. The field has been around for ~70 years; today's boom is the latest wave.",
])

add_heading("Self-check", level=2)
add_bullets([
    "Who coined the term 'AI' and when?",
    "What's the difference between symbolic and connectionist AI?",
    "Why did AI winters happen? What's the lesson?",
])

doc.add_page_break()

# =============== CHAPTER 2: ML FUNDAMENTALS ===============
add_heading("2. Machine Learning Fundamentals", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("Machine learning is the engine room of modern AI. Even if you only ever talk to LLMs, every concept they're built on — overfitting, training, loss functions, regularization — comes from this chapter.")

add_heading("Core concepts", level=2)

add_para("What is machine learning?", bold=True, size=12)
add_para("Traditional programming: you write rules, the computer follows them. Machine learning: you show the computer examples, and it figures out the rules.")
add_callout("Analogy", "Programming is like writing a recipe. ML is like watching grandma cook for a year and learning the pattern yourself.")

add_para("Three flavors of learning", bold=True, size=12)
add_bullets([
    "Supervised learning — Learn from labeled examples (input + correct answer). Like a student studying with an answer key. Used for classification ('is this spam?') and regression ('what's this house worth?').",
    "Unsupervised learning — Find structure in unlabeled data. Like sorting socks without being told the categories. Used for clustering, dimensionality reduction, anomaly detection.",
    "Reinforcement learning — Learn by trial and error, getting rewards or penalties from an environment. Like training a dog with treats. Used for games, robotics, RLHF.",
])
add_para("Two important variants:")
add_bullets([
    "Semi-supervised — a little labeled data + lots of unlabeled. Useful when labeling is expensive.",
    "Self-supervised — the data creates its own labels (e.g., 'predict the next word'). This is how LLMs are pre-trained.",
])

add_para("Overfitting and underfitting", bold=True, size=12)
add_para("Overfitting: the model memorizes the training data and fails on new data. Underfitting: the model is too simple to capture the pattern at all.")
add_callout("Analogy", "Overfitting is the student who memorized every word of last year's exam — and is lost when the questions change. Underfitting is the student who only studied chapter one.")

add_para("The bias-variance tradeoff", bold=True, size=12)
add_para("Bias is error from oversimplifying. Variance is error from being too sensitive to the specific training data. Good ML balances both. More data, simpler models, and regularization push variance down. More features and bigger models push bias down.")

add_para("Train / validation / test split", bold=True, size=12)
add_para("Always split your data: training (where the model learns), validation (where you tune hyperparameters), test (a held-out set used only at the end). Never tune on the test set — that contaminates the estimate of how well you'll do on real new data.")

add_para("Loss functions and gradient descent", bold=True, size=12)
add_para("A loss function measures how wrong your predictions are. Training = minimize the loss. Gradient descent is the dominant way: repeatedly nudge the parameters in the direction that reduces loss the most.")
add_callout("Analogy", "Imagine you're blindfolded on a hill trying to reach the lowest point. You feel the slope under your feet and step downhill. That's gradient descent.")

add_para("Important metrics", bold=True, size=12)
add_bullets([
    "Accuracy — % correct. Misleading on imbalanced data.",
    "Precision — of the items you predicted positive, what fraction really are?",
    "Recall — of the items that really are positive, what fraction did you catch?",
    "F1 — harmonic mean of precision and recall.",
    "AUC-ROC, AUC-PR — area under classification curves; robust to imbalance.",
])
add_callout("Analogy", "Precision = 'of the fish I caught, how many are salmon?' Recall = 'of all the salmon in the lake, how many did I catch?'")

add_para("Regularization", bold=True, size=12)
add_para("Techniques that discourage overly complex models: L1 (Lasso), L2 (Ridge), dropout, early stopping. Think of it as a 'simplicity tax' that fights overfitting.")

add_para("Ensembling", bold=True, size=12)
add_para("Combine many models to do better than any one alone. Random Forest = many decision trees voting (bagging). Gradient Boosting = trees trained sequentially, each correcting the last (boosting). XGBoost, LightGBM, and CatBoost are the go-to libraries.")

add_heading("Real-world examples", level=2)
add_bullets([
    "Spam classification — supervised.",
    "Recommendation systems — mix of supervised + collaborative filtering.",
    "Customer segmentation — unsupervised clustering.",
    "Fraud detection — supervised, heavily imbalanced.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Reporting accuracy on imbalanced data — it hides terrible models.",
    "Tuning on the test set — gives an inflated, useless estimate of generalization.",
    "Data leakage — when info from the future or labels sneaks into your features.",
    "Confusing correlation with causation in feature interpretation.",
])

add_heading("Self-check", level=2)
add_bullets([
    "Why is accuracy misleading for fraud detection?",
    "Explain bias-variance tradeoff in your own words.",
    "What's the difference between batch, mini-batch, and stochastic gradient descent?",
    "Name three regularization techniques and what they do.",
])

doc.add_page_break()

# =============== CHAPTER 3: DEEP LEARNING ===============
add_heading("3. Deep Learning", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("Deep learning is the family of techniques behind nearly every modern AI breakthrough — image recognition, speech, translation, ChatGPT. If ML is the engine, deep learning is the turbocharger.")

add_heading("Core concepts", level=2)

add_para("Neural networks", bold=True, size=12)
add_para("Layers of simple math units ('neurons'). Each neuron multiplies inputs by weights, adds them up, applies a non-linear function, and passes the result on. Stack many layers and you get a 'deep' network that can learn very complex patterns.")
add_callout("Analogy", "Each layer is like a filter. Early layers might detect edges; middle layers detect shapes; deeper layers detect objects. Each builds on what came before.")

add_para("Activation functions", bold=True, size=12)
add_para("The non-linear step inside each neuron. Without it, stacking layers does nothing — the whole network collapses to a single linear function. Common choices:")
add_bullets([
    "ReLU — output = max(0, x). Simple, fast, good gradients. Today's default.",
    "Sigmoid / Tanh — older choices, prone to vanishing gradients in deep networks.",
    "GELU / SwiGLU — smoother variants used in Transformers.",
    "Softmax — used at the output layer for multi-class classification.",
])

add_para("Forward pass and backpropagation", bold=True, size=12)
add_para("Forward pass: feed inputs through the network to get a prediction. Backpropagation: compute how much each weight contributed to the error and nudge it in the right direction. Repeat over batches of data until performance is good.")

add_para("Optimization", bold=True, size=12)
add_bullets([
    "SGD — Stochastic Gradient Descent. The classic.",
    "Mini-batch SGD — process small batches (e.g., 32–512 samples) per step. Modern default.",
    "Adam — adaptive learning rate per parameter. The go-to optimizer in practice.",
])

add_para("Key challenges", bold=True, size=12)
add_bullets([
    "Vanishing gradients — gradients shrink to near-zero through many layers; early layers can't learn. Fixed by ReLU, normalization, and skip connections.",
    "Exploding gradients — gradients blow up. Fixed by gradient clipping and careful initialization.",
    "Overfitting — fixed by dropout, weight decay (L2), early stopping, and data augmentation.",
])

add_para("Architectures you must know", bold=True, size=12)
add_bullets([
    "Feed-forward (MLP) — basic fully-connected layers.",
    "CNN — Convolutional Neural Network. Uses convolutions to detect local patterns. Dominant in vision.",
    "RNN / LSTM / GRU — recurrent networks that process sequences. Now mostly replaced by Transformers.",
    "Transformer — self-attention-based; dominant in NLP and increasingly in vision.",
    "Autoencoder — encoder compresses, decoder reconstructs. Used for denoising and anomaly detection.",
    "GAN — generator + discriminator in a duel; for generating realistic images.",
    "Diffusion model — start from noise and gradually denoise into an image/audio/video.",
])

add_para("Important techniques", bold=True, size=12)
add_bullets([
    "Batch normalization — normalize layer inputs to stabilize training.",
    "Residual / skip connections — add a layer's input to its output, helping gradients flow. Used in ResNet and inside Transformers.",
    "Dropout — randomly turn off neurons during training. Regularization that prevents over-reliance.",
    "Transfer learning — start from a pre-trained model and fine-tune on your task. Saves data and time.",
])

add_heading("Real-world examples", level=2)
add_bullets([
    "Image classification (CNNs, ViTs) — phones, medical imaging.",
    "Speech recognition (RNNs, Transformers) — voice assistants.",
    "Machine translation (Transformers) — Google Translate, DeepL.",
    "Generative models (Diffusion, GANs) — art, image editing.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Thinking 'deeper = better.' Without enough data, deep nets overfit fast.",
    "Ignoring learning rate. It's usually the most important hyperparameter.",
    "Forgetting normalization layers — training becomes wildly unstable.",
])

add_heading("Self-check", level=2)
add_bullets([
    "What does an activation function do? Why is non-linearity essential?",
    "Explain dropout in one sentence and why it helps.",
    "What's the vanishing gradient problem and what fixes it?",
    "Pick three architectures (CNN, RNN, Transformer) and describe one task each is best at.",
])

doc.add_page_break()

# =============== CHAPTER 4: NLP ===============
add_heading("4. Natural Language Processing (NLP)", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("Language is how humans encode most knowledge. NLP is how machines learn to read, understand, and write it. LLMs are NLP all the way down.")

add_heading("Core concepts", level=2)

add_para("Tokenization", bold=True, size=12)
add_para("Breaking text into chunks ('tokens') that the model can crunch. Modern models usually use subword tokens like 'play' + 'ing' so they can handle any word, including ones they've never seen. Common schemes: Byte Pair Encoding (BPE), WordPiece, SentencePiece.")
add_callout("Analogy", "Tokens are like Lego bricks. Subword bricks let you build any word, even one you invented.")

add_para("Embeddings", bold=True, size=12)
add_para("A way to turn each token into a dense vector — a list of numbers — that captures meaning. Words with similar meaning end up close together in this vector space. The classic example: 'king' minus 'man' plus 'woman' lands near 'queen'.")

add_para("Static vs contextual embeddings", bold=True, size=12)
add_para("Static (Word2Vec, GloVe): every word gets the same vector regardless of context. 'Bank' looks the same whether you mean money or a river. Contextual (BERT, GPT): the vector changes based on the surrounding words. This is a huge leap for handling ambiguity.")

add_para("Common NLP tasks", bold=True, size=12)
add_bullets([
    "Classification — spam detection, sentiment analysis, topic labels.",
    "Named Entity Recognition (NER) — finding people, places, dates, etc.",
    "Translation — one language to another.",
    "Summarization — long doc to short summary.",
    "Question answering — answer questions from a passage.",
    "Text generation — open-ended writing (what LLMs do).",
])

add_para("Architectures evolution", bold=True, size=12)
add_bullets([
    "Bag of words → ignored order, simple counting.",
    "Word embeddings (Word2Vec, GloVe) → meaning vectors, but static.",
    "RNNs / LSTMs → handled sequences, but slow and forgetful.",
    "Transformers → parallel + attention → modern NLP.",
])

add_para("Attention and self-attention", bold=True, size=12)
add_para("Attention lets the model decide which other words matter most when processing each word. Self-attention does this within one sequence: each token attends to every other token. This is the engine of the Transformer.")
add_callout("Analogy", "Imagine reading a paragraph and your eyes keep darting back to important earlier words. That's attention.")

add_para("Complexity note", bold=True, size=12)
add_para("Standard self-attention is O(n²) in sequence length — every token attends to every other token. This is why context windows are expensive to scale. Techniques like sparse attention, FlashAttention, and state-space models (Mamba) aim to fix this.")

add_heading("Real-world examples", level=2)
add_bullets([
    "Email spam filters.",
    "Customer support chatbots.",
    "Google Translate / DeepL.",
    "Auto-summarized news.",
    "Voice assistants (the language part).",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Assuming bag-of-words is enough. It throws away order, which matters a lot.",
    "Forgetting that contextual embeddings make a huge difference for ambiguous words.",
    "Underestimating tokenization quirks (numbers, languages, code) — they affect downstream behavior.",
])

add_heading("Self-check", level=2)
add_bullets([
    "What's the difference between static and contextual embeddings?",
    "Why is self-attention O(n²)?",
    "Name three common NLP tasks.",
])

doc.add_page_break()

# =============== CHAPTER 5: COMPUTER VISION ===============
add_heading("5. Computer Vision", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("Vision is how AI sees the world — from camera apps to self-driving cars, medical imaging, and AR filters. It's also where modern deep learning first proved itself.")

add_heading("Core concepts", level=2)

add_para("Convolutions", bold=True, size=12)
add_para("A small filter (e.g., 3×3 pixels) slid across an image to detect local patterns. Early-layer filters detect edges; deeper filters compose those into shapes and objects.")
add_callout("Analogy", "Imagine sliding a tiny stamp across a photo and recording where it matches. That's a convolution.")

add_para("Common vision tasks", bold=True, size=12)
add_bullets([
    "Classification — what's the main object? (cat, dog, car).",
    "Object detection — where are the objects and what are they? (bounding boxes + labels).",
    "Semantic segmentation — label every pixel by class (sky, road, person).",
    "Instance segmentation — like semantic, but also distinguishes separate objects of the same class.",
    "Image generation — create new images from text or other inputs (DALL-E, Stable Diffusion).",
    "OCR — extract text from images.",
])

add_para("Pooling", bold=True, size=12)
add_para("Downsampling to reduce resolution while keeping important features. Max pooling keeps the strongest signal in each region. Helps the model become slightly translation-invariant.")

add_para("Data augmentation", bold=True, size=12)
add_para("Apply random transformations to training images — crops, flips, rotations, color jitter — to make the model more robust. Essential when data is limited.")

add_para("Famous architectures", bold=True, size=12)
add_bullets([
    "LeNet (1998) — pioneering CNN.",
    "AlexNet (2012) — kicked off the deep learning revolution.",
    "VGG, GoogLeNet (Inception), ResNet — deeper, more powerful CNNs.",
    "U-Net — encoder-decoder for segmentation and biomedical imaging.",
    "Mask R-CNN — instance segmentation.",
    "YOLO — real-time object detection.",
    "Vision Transformer (ViT) — treats images as sequences of patches; competitive with CNNs.",
])

add_para("Vision Transformers (ViT)", bold=True, size=12)
add_para("Cut an image into fixed-size patches (e.g., 16×16), embed each patch, and feed them through a Transformer. Proves the Transformer architecture works beyond text.")

add_heading("Real-world examples", level=2)
add_bullets([
    "Face unlock on your phone.",
    "Medical imaging (X-rays, retinas).",
    "Self-driving cars (lane detection, pedestrians).",
    "Quality inspection in manufacturing.",
    "AI photo editors and generators.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Assuming ImageNet pretraining transfers everywhere — it doesn't always (especially medical imaging).",
    "Skipping augmentation when data is limited.",
    "Ignoring bias from non-representative training images (e.g., faces).",
])

add_heading("Self-check", level=2)
add_bullets([
    "What's the difference between object detection and segmentation?",
    "Why do CNNs work well on images?",
    "How does a Vision Transformer treat an image?",
])

doc.add_page_break()

# =============== CHAPTER 6: GenAI & LLMs ===============
add_heading("6. Generative AI & Large Language Models", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("This is the wave you're living through. LLMs and other generative models are powering chatbots, art tools, agents, coding assistants — and reshaping every industry that touches information.")

add_heading("Core concepts", level=2)

add_para("Large Language Models (LLMs)", bold=True, size=12)
add_para("Transformer-based models trained on huge amounts of text to predict the next token. That single, simple objective — repeated trillions of times — produces emergent abilities like answering questions, writing code, and reasoning step-by-step.")
add_callout("Analogy", "An LLM is like an incredibly well-read autocomplete that has read most of the internet. It doesn't 'know' things the way a database does — it's predicting plausible next words from patterns it's seen.")

add_para("The training pipeline", bold=True, size=12)
add_bullets([
    "Pre-training — train on a huge text corpus to predict next tokens. Very expensive, done rarely.",
    "Instruction tuning — fine-tune on instruction-response pairs so it follows directions.",
    "RLHF — Reinforcement Learning from Human Feedback. Humans rank outputs; a reward model is trained on those rankings; RL improves the LLM to maximize reward. Constitutional AI is a similar approach where the model uses a set of principles to self-critique.",
])

add_para("Key terms", bold=True, size=12)
add_bullets([
    "Token — the model's chunk of text. Roughly 0.75 of a word in English.",
    "Context window — max tokens (prompt + response) per call. Modern models range from ~8k to over 1M.",
    "Temperature — controls randomness. Low = deterministic; high = creative.",
    "Top-k / Top-p (nucleus) — alternative sampling strategies that limit token choices.",
    "Hallucination — confident, plausible output that's factually wrong.",
])

add_para("Foundation model", bold=True, size=12)
add_para("A large pre-trained model that serves as the base for many downstream tasks. GPT-4, Claude, Gemini, Llama, and Mistral are foundation models.")

add_para("Multimodal models", bold=True, size=12)
add_para("Handle multiple input/output types — text, image, audio, video. GPT-4o, Claude 3, and Gemini are multimodal.")

add_para("Retrieval-Augmented Generation (RAG)", bold=True, size=12)
add_para("Instead of cramming knowledge into model weights, retrieve relevant documents from a knowledge base and put them in the prompt. The model uses them to answer. Reduces hallucinations, adds fresh knowledge, and lets you cite sources.")
add_callout("Analogy", "RAG is like giving a student an open textbook for an exam. They still need to reason, but they don't have to memorize every fact.")

add_para("Embedding models and vector databases", bold=True, size=12)
add_para("RAG needs a way to find relevant docs. Embedding models turn text into vectors; vector databases (Pinecone, Weaviate, pgvector) store and search them by similarity. This is also how semantic search works.")

add_para("Other important LLM concepts", bold=True, size=12)
add_bullets([
    "Mixture of Experts (MoE) — only some sub-networks activate per token. Bigger total params, similar compute.",
    "Quantization — reduce model precision (e.g., 4-bit) to make it fit on smaller hardware.",
    "Distillation — train a small 'student' model to mimic a big 'teacher'.",
    "LoRA — fine-tune by training small additional matrices, freezing the base model.",
    "Hallucination mitigation — RAG, grounding, citations, lower temperature, careful prompts.",
])

add_para("Diffusion models", bold=True, size=12)
add_para("Generate images, video, or audio by starting from random noise and gradually denoising it into something coherent. Powers Stable Diffusion, DALL-E 3, Midjourney, Sora.")

add_heading("Real-world examples", level=2)
add_bullets([
    "ChatGPT, Claude, Gemini — general-purpose assistants.",
    "GitHub Copilot — code completion.",
    "Customer-support chatbots with RAG over your help docs.",
    "Image generation — Midjourney, Stable Diffusion.",
    "Voice cloning / dubbing.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Trusting LLMs as truth machines. They predict plausible text, not verified facts.",
    "Cranking temperature high for 'creative' answers and then complaining about hallucinations.",
    "Skipping RAG when grounding is needed.",
    "Forgetting that context windows are not free — long prompts cost money and add latency.",
])

add_heading("Self-check", level=2)
add_bullets([
    "Why do LLMs hallucinate?",
    "What's the difference between pre-training, instruction tuning, and RLHF?",
    "When should you use RAG?",
    "Explain MoE and quantization in one sentence each.",
])

doc.add_page_break()

# =============== CHAPTER 7: PROMPT ENGINEERING ===============
add_heading("7. Prompt Engineering", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("LLMs are powerful but literal. Prompting is how you talk to them well — and the difference between a useful answer and a garbage one is often just better instructions.")

add_heading("Core concepts", level=2)

add_para("Zero-shot, one-shot, few-shot", bold=True, size=12)
add_bullets([
    "Zero-shot — no examples in the prompt, just instructions.",
    "One-shot — one example.",
    "Few-shot — several examples demonstrating the pattern.",
])
add_callout("Analogy", "Zero-shot is like asking a new employee 'do this' with no training. Few-shot is showing them three examples first.")

add_para("Chain-of-Thought (CoT)", bold=True, size=12)
add_para("Ask the model to reason step-by-step before answering. Big accuracy gains on math, logic, and planning. The magic phrase: 'Let's think step by step.'")

add_para("System vs user prompts", bold=True, size=12)
add_para("Most chat APIs separate the 'system' prompt (persistent role and rules) from 'user' prompts. System prompts are usually weighted higher and behave more 'authoritatively' — they're where you set the assistant's identity.")

add_para("Role prompting", bold=True, size=12)
add_para("Telling the model who it is. 'You are an expert career coach.' 'You are a meticulous lawyer reviewing this contract.' Shapes tone, depth, and style.")

add_para("Output formatting", bold=True, size=12)
add_para("Tell the model exactly how to structure the response (JSON, bullet list, table, length). This is critical when feeding the output to other software.")

add_para("Self-consistency", bold=True, size=12)
add_para("Sample several CoT responses and take the majority answer. Improves reasoning reliability at the cost of more compute.")

add_para("Prompt injection", bold=True, size=12)
add_para("A security issue: untrusted input (a webpage, document, or message) contains instructions that override your system prompt. Defenses: separate trusted from untrusted content, never give untrusted text the same role as your instructions, and use models trained against injection.")

add_heading("A good prompt template", level=2)
add_para("Most effective prompts include:")
add_bullets([
    "ROLE — who the model should act as.",
    "TASK — what to do, specifically.",
    "CONTEXT — relevant background, constraints, or audience.",
    "EXAMPLES — for unusual formats (few-shot).",
    "OUTPUT FORMAT — how to structure the response.",
    "TONE/LENGTH — short, formal, casual, etc.",
])

add_para("Bad vs better example", bold=True, size=12)
add_para("Bad: 'Tell me about AI.'")
add_para("Better: 'You are an experienced AI tutor. Explain the difference between supervised, unsupervised, and reinforcement learning to a non-technical product manager. Use one concrete example per concept. Keep it under 200 words and use three short paragraphs.'")

add_heading("Common pitfalls", level=2)
add_bullets([
    "Being vague about format. The model will pick something, and you may hate it.",
    "Asking for citations without using RAG. The model will invent them.",
    "Putting critical instructions only at the start of long prompts. Important rules often go at the end too.",
    "Trusting any user-supplied text the same as system instructions.",
])

add_heading("Self-check", level=2)
add_bullets([
    "When would you choose few-shot over zero-shot?",
    "What's prompt injection and how do you defend against it?",
    "Rewrite 'Write me an email about the sale' to be much better.",
])

doc.add_page_break()

# =============== CHAPTER 8: AI AGENTS ===============
add_heading("8. AI Agents", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("Agents are the natural next step after LLMs: not just answering questions, but doing things — calling APIs, running code, browsing, scheduling, sending messages. The hot frontier of applied AI right now.")

add_heading("Core concepts", level=2)

add_para("What is an AI agent?", bold=True, size=12)
add_para("A system that perceives an environment and takes actions to achieve a goal. In practice today: an LLM plus tools plus some memory and planning.")
add_callout("Analogy", "A chatbot is a librarian who answers questions. An agent is an intern who actually goes and does the work.")

add_para("Building blocks", bold=True, size=12)
add_bullets([
    "Reasoning engine — usually an LLM that decides what to do next.",
    "Tools / APIs — search, calculators, email, calendar, CRM, databases, browsers.",
    "Memory — short-term (the conversation) and long-term (vector DB, summaries).",
    "Planner — breaks a goal into steps. Sometimes implicit in the LLM.",
])

add_para("ReAct pattern", bold=True, size=12)
add_para("Reasoning + Acting: the agent alternates 'thought → action → observation' steps. The LLM thinks about what to do, takes an action via a tool, sees the result, and continues.")

add_para("Function calling", bold=True, size=12)
add_para("Modern LLMs can return structured JSON specifying which tool to call and what arguments to pass. Way more reliable than parsing free text.")

add_para("Model Context Protocol (MCP)", bold=True, size=12)
add_para("An emerging open standard for connecting LLMs to tools and data sources. Think of it as USB for AI integrations. Launched by Anthropic in late 2024.")

add_para("Multi-agent systems", bold=True, size=12)
add_para("Multiple specialized agents coordinating — e.g., a researcher agent, a writer agent, and a critic agent. Powerful but harder to debug because failures cascade.")

add_para("Evaluation is hard", bold=True, size=12)
add_para("Unlike a single Q&A, an agent's success depends on a whole multi-step trajectory. You need task-level success metrics (did it finish the goal?) plus per-step traces to debug failures. Subtle issues like infinite loops, repeated tool calls, or wrong-tool selection are common.")

add_heading("Real-world examples", level=2)
add_bullets([
    "Coding agents (Claude Code, Cursor's agent mode) — read and edit codebases.",
    "Customer-support agents that look up account info, refund orders, escalate.",
    "Research agents that browse the web, take notes, and write summaries.",
    "Personal assistant agents that schedule meetings and book travel.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Letting agents take destructive actions (deletes, payments) without human approval.",
    "Forgetting tool error handling — agents loop forever on a flaky API.",
    "Underestimating evaluation. You can't ship an agent you can't measure.",
    "Multi-agent overkill — adds complexity without always improving results.",
])

add_heading("Self-check", level=2)
add_bullets([
    "What four components make up most agentic systems?",
    "What does ReAct stand for?",
    "Why are agents harder to evaluate than chat responses?",
])

doc.add_page_break()

# =============== CHAPTER 9: RL ===============
add_heading("9. Reinforcement Learning", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("RL is the engine behind game-playing AIs, robotic control, and a huge part of how modern LLMs are made helpful (RLHF). It's also conceptually distinct from supervised and unsupervised learning.")

add_heading("Core concepts", level=2)

add_para("The RL loop", bold=True, size=12)
add_para("An agent observes a state, takes an action, gets a reward (and a new state), repeat. The agent's goal is to learn a policy (a mapping from states to actions) that maximizes long-term cumulative reward.")
add_callout("Analogy", "Training a dog with treats. The dog tries actions, gets a treat or scolding, updates its behavior. Repeat thousands of times.")

add_para("Key terminology", bold=True, size=12)
add_bullets([
    "Agent — the learner.",
    "Environment — everything the agent interacts with.",
    "State — current situation.",
    "Action — what the agent can do.",
    "Reward — feedback signal.",
    "Policy — strategy for picking actions.",
    "Value function — expected future reward.",
    "Episode — one full sequence from start to terminal state.",
])

add_para("Exploration vs exploitation", bold=True, size=12)
add_para("Always picking the best-known action means you might miss something better (under-explore). Always trying new things means you never settle (over-explore). Techniques like ε-greedy and Upper Confidence Bound balance them.")

add_para("Q-learning and DQN", bold=True, size=12)
add_para("Q-learning learns Q(s, a) — the expected long-term reward of taking action a in state s. Deep Q-Networks (DQN) use neural nets to approximate Q for huge state spaces. DeepMind famously used DQN to play Atari games from raw pixels.")

add_para("Policy gradient methods", bold=True, size=12)
add_para("Directly learn the policy. Famous algorithms: REINFORCE, A2C, PPO. PPO is widely used (including in RLHF).")

add_para("Markov Decision Process (MDP)", bold=True, size=12)
add_para("The math framework for RL: states, actions, transitions, rewards, with the Markov property — the future depends only on the current state, not the full history.")

add_heading("Real-world examples", level=2)
add_bullets([
    "AlphaGo, AlphaZero — game-playing.",
    "Robotic locomotion and grasping.",
    "Data center cooling (Google reportedly saved energy with RL).",
    "Recommendation systems optimizing long-term engagement.",
    "RLHF — used to fine-tune LLMs like ChatGPT and Claude.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Reward hacking — the agent finds a shortcut to maximize reward in unintended ways.",
    "Sparse rewards — if reward is rare, learning is glacial.",
    "Sample inefficiency — RL often needs millions of interactions. Simulation helps.",
])

add_heading("Self-check", level=2)
add_bullets([
    "What is the exploration-exploitation tradeoff?",
    "Briefly explain Q-learning.",
    "Give one real-world example of RL beyond games.",
])

doc.add_page_break()

# =============== CHAPTER 10: MLOPS ===============
add_heading("10. MLOps & Deployment", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("A model that lives only in a notebook is worthless. MLOps is everything you need to ship ML reliably — and keep it working over time.")

add_heading("Core concepts", level=2)

add_para("What is MLOps?", bold=True, size=12)
add_para("Practices, tooling, and processes to build, deploy, monitor, and maintain ML systems in production. Like DevOps, but with the extra challenges that data and models bring.")

add_para("The ML lifecycle", bold=True, size=12)
add_bullets([
    "Data collection and cleaning.",
    "Feature engineering.",
    "Model training and evaluation.",
    "Deployment (online API, batch, edge).",
    "Monitoring (performance, drift).",
    "Retraining and rollback.",
])

add_para("Versioning", bold=True, size=12)
add_para("You need to version not just code, but data and models. Otherwise reproducing a prediction six months later is impossible. Tools: MLflow, DVC, Weights & Biases.")

add_para("Drift", bold=True, size=12)
add_bullets([
    "Data drift — input distribution changes (new customer base).",
    "Concept drift — the relationship between inputs and target changes (fraud patterns evolve).",
    "Both cause performance to silently degrade. Monitor both.",
])

add_para("Train-serving skew", bold=True, size=12)
add_para("When features are computed differently in training vs production. Classic cause of 'works in offline, fails in prod' bugs. Feature stores (Feast, Tecton, Vertex AI Feature Store) help.")

add_para("Deployment patterns", bold=True, size=12)
add_bullets([
    "Online (real-time API) — low latency, single predictions.",
    "Batch — process millions of items overnight.",
    "Edge — model runs on user devices (phones, IoT).",
    "Streaming — process records as they arrive (Kafka, Flink).",
])

add_para("Safe rollout", bold=True, size=12)
add_bullets([
    "Shadow deployment — new model runs in parallel without serving predictions, so you can compare safely.",
    "Canary / progressive rollout — serve to 1% then 10% then 100%.",
    "A/B testing — measure real-world impact on metrics.",
])

add_para("Monitoring", bold=True, size=12)
add_para("Track input distributions, prediction distributions, latency, errors, and offline metrics on labeled samples. Set alerts. Have a runbook for what to do when something goes wrong.")

add_heading("Real-world examples", level=2)
add_bullets([
    "Recommendation engines retrained nightly.",
    "Credit-scoring models monitored for drift quarterly.",
    "LLM-powered apps with prompt versioning and A/B tests.",
    "Mobile ML models updated with quantization.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Ignoring monitoring. Models silently degrade.",
    "Skipping versioning. You can't reproduce or debug anything.",
    "Deploying without train-serving skew checks.",
    "Treating MLOps as an afterthought — it should start at project planning.",
])

add_heading("Self-check", level=2)
add_bullets([
    "What's the difference between data drift and concept drift?",
    "Why is train-serving skew dangerous?",
    "What are three things you'd monitor on a deployed model?",
])

doc.add_page_break()

# =============== CHAPTER 11: ETHICS ===============
add_heading("11. AI Ethics & Safety", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_heading("Why it matters", level=2)
add_para("AI systems shape who gets a loan, a job, a medical diagnosis, parole. The technical decisions you make have real human consequences. Ethics isn't optional — it's part of building good systems.")

add_heading("Core concepts", level=2)

add_para("Bias and fairness", bold=True, size=12)
add_para("AI systems can systematically disadvantage certain groups — often inherited from biased data, biased labels, or unrepresentative sampling. There are multiple, sometimes incompatible mathematical definitions of fairness (demographic parity, equal opportunity, predictive parity) and choosing among them is itself an ethical decision.")
add_callout("Example", "An ML hiring tool trained on past hires inherits the historical biases of those decisions. It looks 'objective' but bakes in old prejudice.")

add_para("Sources of bias", bold=True, size=12)
add_bullets([
    "Training data that under-represents certain groups.",
    "Biased labels (annotators with prejudices).",
    "Sampling bias (e.g., only urban data).",
    "Feature selection that proxies for protected attributes (zip code → race).",
])

add_para("Explainability and interpretability", bold=True, size=12)
add_para("In high-stakes uses (medical, legal, lending) people deserve to know why an AI decided what it did. Tools include SHAP, LIME, attention visualization, and choosing inherently interpretable models when possible (decision trees, linear models).")

add_para("AI alignment", bold=True, size=12)
add_para("The general challenge of making AI systems do what we actually want, not just what we literally said. Misalignment can be subtle: reward hacking (gaming a metric), specification gaming (literal but wrong), or deceptive alignment in advanced systems.")

add_para("AI safety topics", bold=True, size=12)
add_bullets([
    "Reward hacking — agent exploits a flawed reward.",
    "Specification gaming — literal interpretation, wrong outcome.",
    "Jailbreaking — bypassing safety guardrails on LLMs.",
    "Prompt injection — untrusted input overrides instructions.",
    "Misuse — deepfakes, scams, mass disinformation, malicious code.",
    "Autonomy risk — agents taking irreversible high-impact actions.",
])

add_para("Privacy", bold=True, size=12)
add_para("ML models can memorize training data and leak it. Differential privacy adds mathematical guarantees against this. Other practices: data minimization, encryption, on-device inference, consent.")

add_para("Red teaming", bold=True, size=12)
add_para("Intentionally try to break the model — find safety bugs before users do. Standard pre-release practice for major LLMs.")

add_para("Regulation", bold=True, size=12)
add_bullets([
    "EU AI Act (2024) — first comprehensive AI law. Tiers AI by risk: unacceptable (banned), high (strict requirements), limited, minimal.",
    "GDPR — EU data protection; includes some 'right to explanation' provisions.",
    "Sector-specific rules — HIPAA (US health), FCRA (US credit), etc.",
])

add_heading("Real-world incidents", level=2)
add_bullets([
    "Facial recognition systems with much higher error rates on darker-skinned faces.",
    "A resume screening tool that downgraded women's CVs.",
    "Generative models leaking private training data.",
    "Deepfake voice scams against executives.",
])

add_heading("Common pitfalls", level=2)
add_bullets([
    "Treating ethics as a checkbox at the end.",
    "Reporting only aggregate accuracy — hides per-group disparities.",
    "Assuming 'no protected attribute in features' = no bias. Proxies exist.",
    "Deploying high-stakes models without explainability or appeals.",
])

add_heading("Self-check", level=2)
add_bullets([
    "Name three sources of AI bias.",
    "Why is explainability important in lending or healthcare?",
    "What is reward hacking? Give an example.",
    "What does the EU AI Act do?",
])

doc.add_page_break()

# =============== FINAL REVIEW CHECKLIST ===============
add_heading("12. Final review checklist", level=1, color=RGBColor(0x1E,0x40,0xAF))

add_para("If you can confidently explain each of the following out loud, you're ready for the exam.")

add_para("History & Landscape", bold=True, size=12)
add_bullets([
    "Coining of 'AI' (1956, Dartmouth, McCarthy).",
    "Turing Test vs symbolic vs connectionist AI.",
    "Key milestones: Deep Blue, AlexNet, AlphaGo, Transformer, GPT-3.",
])

add_para("ML Fundamentals", bold=True, size=12)
add_bullets([
    "Supervised, unsupervised, reinforcement, self-supervised learning.",
    "Overfitting / underfitting / bias-variance tradeoff.",
    "Train/val/test splits, cross-validation, regularization.",
    "Precision, recall, F1; accuracy paradox on imbalanced data.",
    "Bagging vs boosting; Random Forest vs XGBoost.",
])

add_para("Deep Learning", bold=True, size=12)
add_bullets([
    "Activation functions; why non-linearity matters.",
    "Backpropagation, optimizers, learning rate.",
    "Vanishing gradients and the fixes (ReLU, BN, residuals).",
    "CNN vs RNN vs Transformer vs Diffusion.",
    "Transfer learning, fine-tuning, LoRA.",
])

add_para("NLP", bold=True, size=12)
add_bullets([
    "Tokenization (BPE, WordPiece).",
    "Static vs contextual embeddings.",
    "Self-attention; O(n²) complexity.",
    "BERT (masked) vs GPT (autoregressive).",
])

add_para("Computer Vision", bold=True, size=12)
add_bullets([
    "Convolutions and pooling.",
    "Classification, detection, segmentation.",
    "Vision Transformer (ViT).",
    "Augmentation, transfer learning.",
])

add_para("Generative AI / LLMs", bold=True, size=12)
add_bullets([
    "Pre-training → instruction tuning → RLHF / Constitutional AI.",
    "Tokens, context window, temperature, top-p.",
    "Hallucinations and RAG.",
    "Embeddings, vector DBs.",
    "MoE, quantization, distillation, LoRA.",
    "Diffusion models for images.",
])

add_para("Prompt Engineering", bold=True, size=12)
add_bullets([
    "Zero/one/few-shot.",
    "Chain-of-thought; self-consistency.",
    "System vs user prompts; role prompting.",
    "Output formatting; prompt injection.",
])

add_para("Agents", bold=True, size=12)
add_bullets([
    "LLM + tools + memory + planner.",
    "ReAct, function calling, MCP.",
    "Why evaluation is harder than for single Q&A.",
])

add_para("Reinforcement Learning", bold=True, size=12)
add_bullets([
    "Agent / environment / state / action / reward / policy.",
    "Exploration vs exploitation.",
    "Q-learning, DQN, policy gradient, PPO.",
    "Reward hacking.",
])

add_para("MLOps & Deployment", bold=True, size=12)
add_bullets([
    "Model and data versioning.",
    "Data drift vs concept drift.",
    "Train-serving skew.",
    "Shadow, canary, A/B deployment.",
    "Monitoring is non-negotiable.",
])

add_para("Ethics & Safety", bold=True, size=12)
add_bullets([
    "Bias sources and mitigations.",
    "Fairness definitions (and their conflicts).",
    "Explainability (SHAP, LIME).",
    "Alignment, reward hacking, specification gaming.",
    "Red teaming, differential privacy.",
    "EU AI Act risk tiers.",
])

add_para("")
add_callout("Final tip", "Don't try to memorize every detail. Aim to be able to give a one-paragraph plain-English explanation of any concept here. That's exam-ready understanding.")

doc.save(OUT)
print(f"Saved: {OUT}")
