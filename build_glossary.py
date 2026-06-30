"""Build the AI Glossary DOCX — alphabetized terms with plain-English definitions."""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

OUT = "/sessions/sharp-fervent-galileo/mnt/outputs/AI-Glossary.docx"

TERMS = [
    ("A/B testing (ML)", "Compare two model versions by serving each to a fraction of real users and measuring which performs better on real metrics."),
    ("Activation function", "A non-linear function applied at each neuron (ReLU, sigmoid, GELU). Without it, stacked layers would collapse into one linear function."),
    ("Adam", "An adaptive gradient-descent optimizer that adjusts the learning rate per parameter. The go-to default for deep learning."),
    ("Agent (AI)", "A system that perceives an environment and takes actions to achieve a goal. In modern usage: LLM + tools + memory + planning."),
    ("AGI (Artificial General Intelligence)", "A hypothetical AI matching or exceeding human cognitive ability across all tasks. Does not exist today."),
    ("Alignment", "The challenge of ensuring AI systems do what humans actually intend, not just what we literally said."),
    ("AlexNet", "A 2012 CNN that won the ImageNet competition by a huge margin, igniting the modern deep-learning era."),
    ("Algorithm", "A step-by-step procedure for solving a problem. In ML: the recipe a model uses to learn from data."),
    ("AlphaGo", "DeepMind's reinforcement-learning system that defeated a human Go champion in 2016 — long considered a milestone AI achievement."),
    ("Attention", "A mechanism that lets each output element 'look at' all input elements with learned weights, focusing on what's relevant."),
    ("Autoencoder", "Neural net that compresses input through a bottleneck and reconstructs it. Used for denoising, compression, anomaly detection."),
    ("Augmentation (data)", "Synthetic variations of training data (random crops, flips, color shifts for images) used to improve generalization."),
    ("Autoregressive model", "A model that generates output one piece at a time, each step conditioned on what it produced previously. GPT works this way."),

    ("Backpropagation", "Algorithm that computes how each weight in a neural net contributed to the error, enabling gradient-descent updates."),
    ("Bag of words", "An early NLP representation: treat a document as the multiset of its words, ignoring order. Mostly historical."),
    ("Bagging", "Train many models on bootstrap samples of data and average their predictions. Random Forest is the classic example."),
    ("Batch", "A subset of training data processed together in one gradient update step."),
    ("Batch normalization", "Normalizes layer inputs across a batch. Stabilizes training and allows higher learning rates."),
    ("BERT", "Google's 2018 bidirectional encoder LLM. Pre-trained by masking random tokens and predicting them. Strong on understanding tasks."),
    ("Bias (model)", "Error from oversimplifying — the model can't capture the real pattern."),
    ("Bias (societal)", "Systematic unfairness in AI outputs, usually inherited from biased data or labels."),
    ("Bias-variance tradeoff", "The fundamental ML tension between underfitting (high bias) and overfitting (high variance)."),
    ("Boosting", "Sequentially train models so each corrects the previous one's errors. Gradient boosting (XGBoost, LightGBM) is the prime example."),
    ("BPE (Byte Pair Encoding)", "A subword tokenization method: start from characters and iteratively merge the most common pairs. Used by GPT."),

    ("Chain-of-Thought (CoT)", "Prompting strategy that asks the model to reason step-by-step before answering. Improves accuracy on complex tasks."),
    ("Classification", "Predicting which category an input belongs to (e.g., spam vs not spam)."),
    ("Clustering", "Unsupervised technique to group similar items without labels (e.g., K-means)."),
    ("CNN (Convolutional Neural Network)", "Neural network using convolutions to detect local patterns. Workhorse of computer vision."),
    ("Concept drift", "When the relationship between inputs and the target changes over time, degrading model performance."),
    ("Confusion matrix", "Grid showing true/false positives and negatives for a classification model. Source of most classification metrics."),
    ("Constitutional AI", "Anthropic's alignment method: train models against a set of guiding principles (a 'constitution') for self-critique."),
    ("Context window", "The maximum number of tokens (prompt + response) an LLM can process in one call."),
    ("Contextual embedding", "Word vector that changes depending on surrounding words. BERT and GPT produce contextual embeddings."),
    ("Convolution", "A small filter (e.g., 3×3) slid across an image to detect local patterns like edges."),
    ("Cross-validation", "Train and test the model on multiple data splits and average results, for a more reliable performance estimate."),

    ("Data drift", "When the input distribution changes over time, hurting model performance."),
    ("Decision tree", "A model that makes decisions by following branching rules. Building block of Random Forests and gradient boosters."),
    ("Deepfake", "AI-generated synthetic media (images, audio, video) crafted to look real. Raises misinformation concerns."),
    ("Deep learning", "Neural networks with many layers, capable of learning complex hierarchical features."),
    ("Differential privacy", "Mathematical guarantee that individual training records can't be reverse-engineered from the model."),
    ("Diffusion model", "Generative model that starts from random noise and gradually denoises into an image, video, or audio."),
    ("Distillation", "Train a small 'student' model to imitate a big 'teacher' model. Compresses capability into less compute."),
    ("DQN (Deep Q-Network)", "Reinforcement-learning algorithm combining Q-learning with deep neural networks. Famously played Atari from pixels."),
    ("Dropout", "Randomly turn off neurons during training to prevent over-reliance. A common regularization technique."),

    ("Edge AI", "Running models on user devices (phones, IoT) instead of the cloud. Better privacy and latency."),
    ("Embedding", "A dense vector representation of an item (word, image, user) such that similar items are close in vector space."),
    ("Encoder / Decoder", "Encoder turns input into a representation; decoder turns it into output. Used in translation, summarization, autoencoders."),
    ("Ensemble", "A model that combines multiple smaller models. Random Forest, gradient boosting, and stacking are common forms."),
    ("Epoch", "One complete pass through the training dataset during training."),
    ("EU AI Act", "First comprehensive AI regulation (EU, 2024). Tiers AI by risk (unacceptable, high, limited, minimal)."),
    ("Explainability", "Understanding why a model produced a given output. Critical for high-stakes uses."),
    ("Exploration vs exploitation", "The reinforcement-learning tradeoff between trying new actions (explore) and using known-good ones (exploit)."),

    ("Feature", "An individual measurable input to a model (e.g., age, pixel value, word frequency)."),
    ("Feature engineering", "Crafting or transforming features to improve model performance. Especially important for tabular data."),
    ("Feature store", "Centralized service that stores and serves features consistently across training and inference."),
    ("Few-shot prompting", "Including a small number of example input-output pairs in a prompt to teach the desired pattern."),
    ("Fine-tuning", "Continuing training of a pre-trained model on a smaller, task-specific dataset."),
    ("FLOPS", "Floating-point operations per second — a measure of compute power."),
    ("Foundation model", "A large pre-trained model that serves as the base for many downstream tasks."),
    ("F1 score", "Harmonic mean of precision and recall. Useful summary metric for imbalanced classification."),
    ("Function calling", "An LLM feature where the model returns structured JSON specifying which tool to invoke and with what arguments."),

    ("GAN (Generative Adversarial Network)", "A generator and a discriminator trained against each other. The generator creates fakes; the discriminator tries to spot them."),
    ("Generative AI", "AI that creates new content — text, images, audio, video, code — rather than just classifying or predicting."),
    ("GELU", "Smooth activation function commonly used in Transformers; an alternative to ReLU."),
    ("Gradient", "The direction and magnitude of steepest increase in a loss function. Gradient descent moves the opposite way."),
    ("Gradient descent", "Optimization algorithm that repeatedly updates parameters in the direction that decreases the loss."),
    ("Gradient boosting", "Ensemble that trains decision trees sequentially, each correcting the errors of the previous. XGBoost is a famous library."),
    ("GPT", "Generative Pre-trained Transformer. OpenAI's family of autoregressive LLMs."),
    ("GPU", "Graphics Processing Unit. Parallel hardware that accelerates deep learning."),

    ("Hallucination", "When an LLM produces confident, plausible-sounding output that is factually wrong or fabricated."),
    ("Hyperparameter", "A setting you choose before training (learning rate, batch size, number of layers) — not learned by the model."),
    ("Human-in-the-loop", "Inserting human approval into a workflow at critical or high-risk steps."),

    ("ImageNet", "A massive labeled image dataset that drove the deep learning revolution in computer vision."),
    ("Inference", "Using a trained model to make predictions on new data."),
    ("Instance segmentation", "Vision task that labels every pixel by class AND distinguishes individual object instances."),
    ("Instruction tuning", "Fine-tuning an LLM on instruction-response pairs so it follows directions instead of just continuing text."),

    ("Jailbreaking (LLM)", "User attempts to bypass an LLM's safety guardrails via clever prompts."),

    ("K-means", "Unsupervised clustering algorithm that partitions data into k clusters around centers it learns iteratively."),
    ("K-nearest neighbors (KNN)", "Simple algorithm that classifies a new point based on the labels of its k nearest neighbors."),

    ("Label", "The 'correct answer' for a supervised training example."),
    ("Latent space", "The compressed internal representation a generative model uses. Meaningful directions in latent space correspond to attributes."),
    ("Learning rate", "How big a step gradient descent takes. The most important hyperparameter to tune in most networks."),
    ("LLM (Large Language Model)", "A Transformer-based model trained on huge text corpora to predict the next token."),
    ("LoRA", "Low-Rank Adaptation. Fine-tunes a model efficiently by training small additional matrices and freezing the base model."),
    ("Loss function", "A formula that scores how wrong predictions are. Training minimizes it."),
    ("LSTM", "Long Short-Term Memory. A specialized RNN with gates that handles long sequences better than vanilla RNNs."),

    ("Machine learning (ML)", "Systems that learn patterns from data instead of being explicitly programmed."),
    ("Markov Decision Process (MDP)", "Mathematical framework for RL: states, actions, transitions, rewards, with the Markov property."),
    ("Masked language modeling", "Training objective where random tokens are hidden and the model learns to predict them from context. Used by BERT."),
    ("MCP (Model Context Protocol)", "Open standard from Anthropic (2024) for connecting LLMs to tools and data sources."),
    ("Mini-batch", "A small batch (e.g., 32–512 samples) used for one gradient step. Modern default for deep learning."),
    ("Mixture of Experts (MoE)", "Architecture where only a subset of 'expert' subnetworks activate per input token. Big total params, similar compute."),
    ("MLOps", "Practices for building, deploying, and maintaining ML systems reliably in production."),
    ("Model card", "Standardized documentation describing a model's capabilities, training data, biases, and intended use."),
    ("Multimodal model", "A model that handles multiple input/output modalities (text, image, audio, video)."),
    ("Multi-task learning", "Training one model on multiple related tasks at once. Often improves generalization."),

    ("Named Entity Recognition (NER)", "NLP task of identifying people, places, organizations, dates, etc., in text."),
    ("Neural network", "Layers of weighted simple units ('neurons') that transform inputs into outputs."),
    ("Normalization", "Scaling features (or activations) to a consistent range to stabilize training."),

    ("Object detection", "Vision task of finding objects in an image with bounding boxes and class labels."),
    ("OCR (Optical Character Recognition)", "Extracting text from images or scanned documents."),
    ("Overfitting", "When a model memorizes training data and fails to generalize to new data."),
    ("One-hot encoding", "Representing a categorical value as a vector with a single 1 in the position of its category."),

    ("Parameter", "A value the model learns during training (e.g., a weight in a neural net). Big LLMs have hundreds of billions."),
    ("PCA (Principal Component Analysis)", "Unsupervised dimensionality-reduction technique that finds directions of maximum variance."),
    ("Perceptron", "The original simple neural unit (1957). Modern neurons are descendants."),
    ("Policy (RL)", "The agent's strategy: a mapping from states to actions."),
    ("Pooling", "Downsampling layer in a CNN (max pool, average pool) that reduces resolution while retaining important features."),
    ("PPO (Proximal Policy Optimization)", "A widely used RL algorithm; also used inside RLHF for LLM training."),
    ("Pre-training", "Training a model from scratch on huge general data. Very expensive; done rarely."),
    ("Precision", "Of items predicted positive, what fraction really are positive."),
    ("Prompt engineering", "The practice of writing effective instructions for LLMs."),
    ("Prompt injection", "Security issue where untrusted input tries to override an LLM's system instructions."),

    ("Q-learning", "Model-free RL algorithm that learns Q(s, a) — expected long-term reward for taking action a in state s."),
    ("Quantization", "Reducing the numerical precision of model weights (e.g., 16-bit → 4-bit) to shrink and speed up the model."),

    ("Random Forest", "Ensemble of decision trees trained on random subsets of data (bagging). Strong baseline for tabular ML."),
    ("RAG (Retrieval-Augmented Generation)", "Retrieve relevant docs and include them in the prompt to ground an LLM in facts."),
    ("ReAct", "Reasoning + Acting. Agent pattern of alternating thought → action → observation steps."),
    ("Recall", "Of items that should be flagged, what fraction did the model catch."),
    ("Recurrent Neural Network (RNN)", "Network that processes sequences with loops, carrying a hidden state. Largely replaced by Transformers."),
    ("Regression", "Predicting a continuous numerical value."),
    ("Regularization", "Techniques (L1, L2, dropout, early stopping) that discourage overly complex models to fight overfitting."),
    ("Reinforcement Learning (RL)", "Learning by trial and error from reward signals in an environment."),
    ("ReLU", "Rectified Linear Unit. Activation function: output = max(0, x). The default in modern deep nets."),
    ("Residual connection", "A shortcut that adds a layer's input to its output. Helps train very deep networks."),
    ("Reward (RL)", "Numeric feedback the agent gets after each action. Positive for desired behavior, negative for undesired."),
    ("Reward hacking", "When an RL agent finds a shortcut that maximizes the reward in unintended ways."),
    ("RLHF (Reinforcement Learning from Human Feedback)", "Use human preference rankings to train a reward model, then RL-tune the LLM against it."),

    ("Sampling (generation)", "How an LLM picks the next token given probabilities. Strategies include greedy, top-k, top-p (nucleus), temperature."),
    ("Self-attention", "Each token in a sequence attends to every other token. Core mechanism of the Transformer."),
    ("Self-supervised learning", "The model creates its own labels from the data (e.g., predict the next word). Powers most LLMs."),
    ("Semantic segmentation", "Vision task that labels every pixel of an image with a class (sky, road, person)."),
    ("Semi-supervised learning", "Training with a small amount of labeled data and a lot of unlabeled data."),
    ("Sentiment analysis", "NLP task of classifying text by emotional tone (positive, negative, neutral)."),
    ("SGD (Stochastic Gradient Descent)", "Optimization that uses random subsets (mini-batches) of data per step. Standard for deep learning."),
    ("Shadow deployment", "Run a new model in parallel with the production model without serving its predictions — for safe comparison."),
    ("SHAP", "An explainability method that assigns each feature a contribution to a specific prediction."),
    ("Specification gaming", "AI literally satisfies the goal you wrote but violates the goal you meant. A form of misalignment."),
    ("State (RL)", "A snapshot of the environment used by the agent to decide its next action."),
    ("Static embedding", "Word embedding that's the same regardless of context (Word2Vec, GloVe)."),
    ("Supervised learning", "Learning from labeled input-output examples."),

    ("Temperature (LLM)", "Sampling parameter that controls randomness. Low = deterministic; high = creative/random."),
    ("Token", "The basic unit of text an LLM consumes — often a subword."),
    ("Tokenization", "Splitting raw text into tokens the model can process."),
    ("Top-k / Top-p", "Sampling strategies that restrict which tokens an LLM may choose. Top-p (nucleus) keeps tokens until cumulative probability ≥ p."),
    ("TPU (Tensor Processing Unit)", "Google's custom chip designed for ML workloads. Alternative to GPUs."),
    ("Train-serving skew", "When features are computed differently in training vs production, causing prod performance to mysteriously drop."),
    ("Transfer learning", "Start from a pre-trained model and fine-tune for your specific task. Saves data and compute."),
    ("Transformer", "Neural-net architecture based on self-attention. Powers nearly every modern LLM, plus many vision and audio models."),
    ("Turing Test", "Alan Turing's 1950 thought experiment: a machine is intelligent if you can't reliably tell it apart from a human in conversation."),

    ("Underfitting", "When a model is too simple to capture the real pattern in the data."),
    ("Unsupervised learning", "Learning patterns from unlabeled data (clustering, dimensionality reduction)."),

    ("Validation set", "Held-out data used to tune hyperparameters during training. Separate from train and test."),
    ("Vanishing gradient", "When gradients shrink to near-zero through many layers, preventing early layers from learning."),
    ("Vector database", "Database optimized for storing and querying vectors by similarity. Powers RAG and semantic search."),
    ("Vision Transformer (ViT)", "Treats an image as a sequence of patches and feeds them through a Transformer. Strong vision model."),

    ("Weight", "A learned numerical parameter in a neural network."),
    ("Word2Vec", "Classic algorithm for learning static word embeddings. Captures semantic similarity in vectors."),
    ("WordPiece", "Subword tokenization scheme used by BERT and others."),

    ("XGBoost", "Popular gradient boosting library. Strong on tabular data."),
    ("YOLO (You Only Look Once)", "Family of fast, real-time object-detection models."),
    ("Zero-shot prompting", "Asking an LLM to do a task with no examples — just instructions."),
]

doc = Document()

# Page setup
for section in doc.sections:
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)

# Title
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = title.add_run("\n\nAI Glossary")
r.bold = True
r.font.size = Pt(34)
r.font.color.rgb = RGBColor(0x1E, 0x40, 0xAF)

sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
sr = sub.add_run("\nA plain-English reference to ~150 AI terms")
sr.italic = True
sr.font.size = Pt(13)
sr.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

note = doc.add_paragraph()
note.alignment = WD_ALIGN_PARAGRAPH.CENTER
nr = note.add_run("\n\nUpload this as a Notebook LM source and you can ask:\n'Define X', 'compare X and Y', 'which terms are related to Z'.")
nr.font.size = Pt(11)
nr.font.color.rgb = RGBColor(0x77, 0x77, 0x77)

doc.add_page_break()

# Sort by lowercased term, ignoring leading punctuation
TERMS_SORTED = sorted(TERMS, key=lambda x: x[0].lower())

# Group by first letter
current_letter = None
for term, defn in TERMS_SORTED:
    first = term[0].upper()
    if first != current_letter:
        current_letter = first
        h = doc.add_heading(first, level=2)
        for run in h.runs:
            run.font.color.rgb = RGBColor(0x1E, 0x40, 0xAF)
    p = doc.add_paragraph()
    r1 = p.add_run(term)
    r1.bold = True
    r1.font.size = Pt(12)
    p.add_run(" — ")
    r2 = p.add_run(defn)
    r2.font.size = Pt(11)

doc.save(OUT)
print(f"Saved: {OUT}")
print(f"Terms: {len(TERMS)}")
