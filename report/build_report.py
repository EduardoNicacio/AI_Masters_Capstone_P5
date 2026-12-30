"""Build report/module_summary.docx from the untouched APA 7 Word template.

The script opens the template without modifying it, fills the title page,
replaces the template placeholders with the report sections, keeps the
template's own page breaks, and copies paragraph and run properties from the
template's sample paragraphs. Fonts, sizes, margins, spacing, line heights,
and headers are never set here; every paragraph style comes from the template.
Tables adopt the template's normal table style and default paragraph style,
with only the horizontal rules expected of an APA table.

Run from the repository root with:
    .venv\\Scripts\\python.exe report\\build_report.py
    .venv\\Scripts\\python.exe report\\italicize_symbols.py
"""

from copy import deepcopy
from datetime import date
from hashlib import sha256
from pathlib import Path
import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from docx.text.paragraph import Paragraph

REPO_ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_PATH = REPO_ROOT / "report" / "template" / "apa-7-template-word-doc.docx"
OUTPUT_PATH = REPO_ROOT / "report" / "module_summary.docx"

# The template must be the untouched file supplied for the capstone.
EXPECTED_TEMPLATE_SHA256 = (
    "5d2911d31dc2fec3d31f98586e6e04cdbb9299a9606fe78d0001336fdda15398"
)

TITLE = (
    "Continuing Brothers Grimm Fairy Tales With a Fine-Tuned DistilGPT2 "
    "Language Model"
)
AUTHOR = "Eduardo Claudio Nicacio"
INSTITUTION = "Udacity Institute of AI & Technology"
COURSE = "Master of Science in Artificial Intelligence"
INSTRUCTOR = "n/a"
BUILD_DATE = f"{date.today().strftime('%B')} {date.today().day}, {date.today().year}"

# Paragraph positions in the untouched template (0-based), verified from its XML.
TITLE_INDEX = 0
AUTHOR_INDEX = 2
INSTITUTION_INDEX = 3
COURSE_INDEX = 4
INSTRUCTOR_INDEX = 5
DUE_DATE_INDEX = 6
TITLE_PAGE_BREAK_INDEX = 7
REPEATED_TITLE_INDEX = 8
BODY_SAMPLE_INDEX = 9
HEADING_SAMPLE_INDEX = 10
REFERENCE_PAGE_BREAK_INDEX = 25
REFERENCE_HEADING_INDEX = 26
REFERENCE_SAMPLE_INDEX = 27
CLOSING_LINE_INDEX = 28

# Placeholder and spacer paragraphs that contain no page break and no section
# properties, so they can be removed outright. Paragraph 25 holds the page
# break before "References" and is kept; paragraph 29 is already empty.
REMOVED_PLACEHOLDER_INDICES = list(range(9, 25)) + [REFERENCE_SAMPLE_INDEX, CLOSING_LINE_INDEX]

# Placeholder strings that must not survive anywhere in the finished report.
FORBIDDEN_PLACEHOLDERS = (
    "Antioch",
    "AUSB",
    "Your Full Title",
    "Your Name Here",
    "goes here",
    "Input your references",
    "First Sub-heading",
    "See other",
)

# The seven report headings required by the project instructions, in order.
# "References" is the template's own heading and is kept in place by the builder.
EXPECTED_HEADINGS = [
    "Overview",
    "Dataset or Prompt Description",
    "Model Design and Training Approach",
    "Output Evaluation and Interpretation",
    "Ethical Considerations and Responsible Use",
    "Limitations and Future Improvements",
]

# ---------------------------------------------------------------------------
# Citations and references. Every reference below was opened and verified
# during the build (see notes.md, Section 5). Each reference is matched to the
# in-text forms that cite it, so the guard can check both directions:
# every reference is cited, and no citation appears without a reference.
# ---------------------------------------------------------------------------
REFERENCE_CITATIONS = (
    ("Bender", ("Bender et al. (2021)", "Bender et al., 2021")),
    ("Carlini", ("Carlini et al. (2021)", "Carlini et al., 2021")),
    ("Grimm", ("Grimm & Grimm (2001)", "Grimm & Grimm, 2001",
               "Grimm and Grimm (2001)", "Grimm and Grimm, 2001")),
    ("Holtzman", ("Holtzman et al. (2020)", "Holtzman et al., 2020")),
    ("Hugging Face", ("Hugging Face (n.d.)", "Hugging Face, n.d.")),
    ("Loshchilov", ("Loshchilov & Hutter (2019)", "Loshchilov & Hutter, 2019",
                    "Loshchilov and Hutter (2019)", "Loshchilov and Hutter, 2019")),
    ("Paszke", ("Paszke et al. (2019)", "Paszke et al., 2019")),
    ("Radford", ("Radford et al. (2019)", "Radford et al., 2019")),
    ("Vaswani", ("Vaswani et al. (2017)", "Vaswani et al., 2017")),
    ("Wolf", ("Wolf et al. (2020)", "Wolf et al., 2020")),
)

# Reference entries in alphabetical order by first author's surname. Each entry
# is a list of (text, bold, italic) segments; None keeps the template value.
REFERENCES = [
    [
        ("Bender, E. M., Gebru, T., McMillan-Major, A., & Shmitchell, S. (2021). "
         "On the dangers of stochastic parrots: Can language models be too big? In ",
         None, None),
        ("Proceedings of the 2021 ACM Conference on Fairness, Accountability, and "
         "Transparency", None, True),
        (" (pp. 610\u2013623). Association for Computing Machinery. "
         "https://doi.org/10.1145/3442188.3445922", None, None),
    ],
    [
        ("Carlini, N., Tram\u00e8r, F., Wallace, E., Jagielski, M., Herbert-Voss, "
         "A., Lee, K., Roberts, A., Brown, T., Song, D., Erlingsson, \u00da., "
         "Oprea, A., & Raffel, C. (2021). Extracting training data from large "
         "language models. In ", None, None),
        ("30th USENIX Security Symposium (USENIX Security 21)", None, True),
        (" (pp. 2633\u20132650). USENIX Association. "
         "https://www.usenix.org/conference/usenixsecurity21/presentation/"
         "carlini-extracting", None, None),
    ],
    [
        ("Grimm, J., & Grimm, W. (2001). ", None, None),
        ("Grimms\u2019 fairy tales", None, True),
        (" (E. Taylor & M. Edwardes, Trans.). Project Gutenberg. "
         "https://www.gutenberg.org/ebooks/2591", None, None),
    ],
    [
        ("Holtzman, A., Buys, J., Du, L., Forbes, M., & Choi, Y. (2020). The "
         "curious case of neural text degeneration. In ", None, None),
        ("8th International Conference on Learning Representations (ICLR 2020)",
         None, True),
        (". https://arxiv.org/abs/1904.09751", None, None),
    ],
    [
        ("Hugging Face. (n.d.). ", None, None),
        ("DistilGPT2", None, True),
        (" [Large language model]. Hugging Face. "
         "https://huggingface.co/distilbert/distilgpt2", None, None),
    ],
    [
        ("Loshchilov, I., & Hutter, F. (2019). Decoupled weight decay "
         "regularization. In ", None, None),
        ("7th International Conference on Learning Representations (ICLR 2019)",
         None, True),
        (". https://arxiv.org/abs/1711.05101", None, None),
    ],
    [
        ("Paszke, A., Gross, S., Massa, F., Lerer, A., Bradbury, J., Chanan, G., "
         "Killeen, T., Lin, Z., Gimelshein, N., Antiga, L., Desmaison, A., "
         "K\u00f6pf, A., Yang, E., DeVito, Z., Raison, M., Tejani, A., "
         "Chilamkurthy, S., Steiner, B., Fang, L., \u2026 Chintala, S. (2019). "
         "PyTorch: An imperative style, high-performance deep learning library. In ",
         None, None),
        ("Advances in Neural Information Processing Systems", None, True),
        (" (Vol. 32). Curran Associates. "
         "https://proceedings.neurips.cc/paper/2019/hash/"
         "bdbca288fee7f92f2bfa9f7012727740-Abstract.html", None, None),
    ],
    [
        ("Radford, A., Wu, J., Child, R., Luan, D., Amodei, D., & Sutskever, I. "
         "(2019). ", None, None),
        ("Language models are unsupervised multitask learners", None, True),
        (". OpenAI. https://cdn.openai.com/better-language-models/"
         "language_models_are_unsupervised_multitask_learners.pdf", None, None),
    ],
    [
        ("Vaswani, A., Shazeer, N., Parmar, N., Uszkoreit, J., Jones, L., "
         "Gomez, A. N., Kaiser, \u0141., & Polosukhin, I. (2017). Attention is "
         "all you need. In ", None, None),
        ("Advances in Neural Information Processing Systems", None, True),
        (" (Vol. 30). Curran Associates. "
         "https://proceedings.neurips.cc/paper_files/paper/2017/hash/"
         "3f5ee243547dee91fbd053c1c4a845aa-Abstract.html", None, None),
    ],
    [
        ("Wolf, T., Debut, L., Sanh, V., Chaumond, J., Delangue, C., Moi, A., "
         "Cistac, P., Rault, T., Louf, R., Funtowicz, M., Davison, J., "
         "Shleifer, S., von Platen, P., Ma, C., Jernite, Y., Plu, J., Xu, C., "
         "Le Scao, T., Gugger, S., \u2026 Rush, A. M. (2020). Transformers: "
         "State-of-the-art natural language processing. In Q. Liu & D. Schlangen "
         "(Eds.), ", None, None),
        ("Proceedings of the 2020 Conference on Empirical Methods in Natural "
         "Language Processing: System Demonstrations", None, True),
        (" (pp. 38\u201345). Association for Computational Linguistics. "
         "https://doi.org/10.18653/v1/2020.emnlp-demos.6", None, None),
    ],
]

# ---------------------------------------------------------------------------
# APA tables. Each table is a tuple (number, italic title, columns, rows, note).
# Cells are either plain strings or lists of (text, bold, italic) segments.
# ---------------------------------------------------------------------------
TABLE_1 = (
    "Table 1",
    "Composition of the Grimms\u2019 Fairy Tales Corpus and Whole-Tale Split",
    [
        "Split",
        "Tales",
        "Words",
        "Tokens",
        "128-token blocks",
    ],
    [
        ["Training", "51", "83,020", "109,180", "852"],
        ["Validation", "6", "7,742", "9,920", "77"],
        ["Test", "7", "9,838", "12,846", "100"],
        ["Total", "64", "100,600", "131,946", "1,029"],
    ],
    [
        ("Note. ", None, True),
        (
            "Token counts use the GPT-2 byte-level BPE tokenizer and include one "
            "end-of-text token per tale (131,882 content tokens plus 64 markers). "
            "Blocks are non-overlapping 128-token sequences built within each "
            "split; trailing tokens that did not fill a block were dropped (124, "
            "64 and 46 tokens for training, validation and test). The split was "
            "drawn once by whole tale with seed 42.",
            None,
            None,
        ),
    ],
)

TABLE_2 = (
    "Table 2",
    "Perplexity and Overall Output Metrics for the Base and Fine-Tuned Models",
    [
        "Model",
        "Validation perplexity",
        "Test perplexity",
        "Repeated-trigram ratio",
        "Distinct-token ratio",
        "Longest shared sequence (words)",
    ],
    [
        ["Base", "40.88", "44.58", "0.3532", "0.4477", "3.61"],
        ["Fine-tuned", "26.43", "29.56", "0.2645", "0.4623", "4.54"],
    ],
    [
        ("Note. ", None, True),
        (
            "Perplexity is exp(mean cross-entropy) over 77 validation and 100 test "
            "blocks (9,779 and 12,700 predicted tokens); the fine-tuned model is "
            "the epoch-4 checkpoint. Output metrics average the 28 continuations "
            "per model (7 prompts \u00d7 4 decoding strategies). Repeated-trigram "
            "ratio is the share of trigram positions whose trigram occurred "
            "earlier in the same continuation; lower is less repetitive. "
            "Distinct-token ratio is unique tokens divided by total tokens; "
            "higher is more varied. Longest shared sequence is the mean "
            "per-continuation longest lower-case word sequence that also occurs "
            "in a training tale.",
            None,
            None,
        ),
    ],
)

TABLES = {table[0]: table for table in (TABLE_1, TABLE_2)}

# Column widths in inches (each table spans the 6.5-inch text width).
TABLE_WIDTHS = {
    "Table 1": [1.35, 0.85, 1.20, 1.20, 1.90],
    "Table 2": [1.15, 1.10, 1.05, 1.10, 1.05, 1.05],
}

# Body blocks in report order: ("heading", text), ("body", text),
# ("table", table number), or ("figure", (number, italic title, image path, width in inches)).
BODY_BLOCKS = [
    ("heading", "Overview"),
    (
        "body",
        "This report examines a generative text system that continues the opening "
        "of a Brothers Grimm fairy tale in the style of the Project Gutenberg "
        "English translation. The model is DistilGPT2 (distilbert/distilgpt2 at "
        "a pinned revision), a six-layer decoder-only transformer language model "
        "distilled from GPT-2 (Hugging Face, n.d.; Radford et al., 2019). The "
        "base model was fine-tuned for causal next-token prediction on 51 "
        "training tales from Grimms\u2019 Fairy Tales (Grimm & Grimm, 2001) and "
        "compared with the unmodified base model on seven prompts cut by code "
        "from the openings of held-out test tales. The task is generative rather "
        "than classificatory: no single correct continuation exists, so the "
        "evaluation combines held-out perplexity, repetition and variety ratios, "
        "a memorisation check, pronoun and role counts, and a close reading of "
        "all 56 generated continuations. The main finding is that fine-tuning "
        "clearly shifted the surface style towards the translation and reduced "
        "held-out perplexity by about a third, but did not produce reliable plot "
        "or character coherence.",
    ),
    ("heading", "Dataset or Prompt Description"),
    (
        "body",
        "The corpus is Project Gutenberg eBook #2591, Grimms\u2019 Fairy Tales, an "
        "English collection based on translations by Edgar Taylor and Marian "
        "Edwardes (Grimm & Grimm, 2001). The copy used here was downloaded from "
        "Project Gutenberg and checked against the SHA-256 digest recorded in the "
        "project\u2019s fetch script (560,164 bytes; digest "
        "377ebb8ca06cd8bc0b1015ddb54766c44f50dece731c53bb030f1cc00f54092a). "
        "The 852-character Gutenberg header and 18,802-character footer, "
        "including the licence, were removed in code; the remaining body is "
        "530,057 characters of valid UTF-8. Splitting it at the "
        "table-of-contents headings and matching each title to an unindented "
        "body heading exactly once gave 66 unique headings. Two (The Adventures "
        "of Chanticleer and Partlet and The Wedding of Mrs Fox) are parent "
        "headings with no text before their sub-headings, so 64 tales with "
        "100,600 words and 131,882 GPT-2 content tokens were kept. Tale length "
        "is right-skewed: 249\u20133,780 words and 306\u20135,200 tokens, with a "
        "median of 1,389 words and 1,862 tokens; the shortest tale is The Old "
        "Man and His Grandson and the longest is The Story of the Youth Who Went "
        "Forth to Learn What Fear Was. There are no duplicate tales under "
        "case- and whitespace-normalised comparison. Curly quotation marks were "
        "kept (2,805 right single quotes, 2,311 left single quotes, 13 each of "
        "left and right double quotes, and one \u00e4), because they are part of "
        "the source\u2019s typography and become a visible stylistic signal later.",
    ),
    (
        "body",
        "The tokenizer is the GPT-2 byte-level byte-pair encoding tokenizer with "
        "50,257 tokens and <|endoftext|> as end-of-text marker (Radford et al., "
        "2019). Each tale has one end-of-text marker appended, and the 64 tales "
        "were split by whole tale, with seed 42, into 51 training, 6 validation "
        "and 7 test tales, giving 83,020, 7,742 and 9,838 words and 109,180, "
        "9,920 and 12,846 tokens including the markers (Table 1). Each split was "
        "then cut into non-overlapping 128-token blocks; trailing tokens that did "
        "not fill a block were dropped (124, 64 and 46), leaving 852 training, 77 "
        "validation and 100 test blocks. No block mixes two tales from different "
        "splits, but a block can begin in the middle of a sentence, so the model "
        "is trained on local next-token prediction rather than full tale "
        "structure. The validation and especially test sets are small (6 and 7 "
        "tales), and the test set was not used for any training or checkpoint "
        "decision.",
    ),
    (
        "body",
        "The evaluation prompts were not written by hand or by an AI tool. A "
        "short code cell took the first 25 tokens of seven held-out test "
        "tales\u2014The Twelve Dancing Princesses, Snow-White and Rose-Red, 2. "
        "How Chanticleer and Partlet Went to Visit Mr Korbes, Fundevogel, The Fox "
        "and the Horse, Hans in Luck and 1. How They Went to the Mountains to Eat "
        "Nuts\u2014and used the decoded prefix unchanged as prompts P1\u2013P7 "
        "(for example, P1 is \u201cThere was a king who had twelve beautiful "
        "daughters. They slept in twelve beds all in one room; and when they went "
        "to\u201d). Because the prompt text comes from the held-out split, any "
        "continuation that fits it can be compared with an unseen story opening "
        "rather than with memorised training text. Table 1 summarises the split.",
    ),
    ("table", "Table 1"),
    ("heading", "Model Design and Training Approach"),
    (
        "body",
        "DistilGPT2 is a decoder-only transformer with a language-modelling head "
        "(GPT2LMHeadModel in Hugging Face Transformers; Wolf et al., 2020). The "
        "printed module tree shows six transformer blocks, twelve attention "
        "heads, a 768-dimensional embedding width and a 1,024-position learned "
        "context; the vocabulary is 50,257 tokens. In each block, pre-layer "
        "normalisation is followed by masked multi-head self-attention and a "
        "feed-forward network that expands 768 dimensions to 3,072 and back, "
        "using GELU activation and dropout 0.1. Causal masking makes each "
        "position depend only on itself and earlier positions, which is the "
        "defining property needed for left-to-right continuation (Vaswani et al., "
        "2017; Radford et al., 2019). The output projection is tied to the input "
        "embedding matrix, and the model has 81,912,576 trainable parameters. "
        "That figure matches Hugging Face\u2019s documentation of DistilGPT2 as "
        "an approximately 82-million-parameter distilled version of the "
        "124-million-parameter GPT-2 (Hugging Face, n.d.).",
    ),
    (
        "body",
        "DistilGPT2 was chosen for three practical reasons. First, its causal "
        "objective directly matches next-token generation, whereas a masked "
        "model such as BERT is not trained to continue text. Second, it is small "
        "enough for full fine-tuning on the 4 GB laptop GPU used here: float32 "
        "weights occupy roughly 0.33 GB before gradients and optimiser state, and "
        "every epoch took about 24\u201328 seconds. Third, it already models "
        "English syntax and some narrative vocabulary from pretraining, so the 51 "
        "training tales (about 109,000 tokens) are used to shift style rather "
        "than to teach the language from scratch. All 81.9 million parameters "
        "were updated; freezing the transformer would have limited the style "
        "change to the output layer, whereas attention and feed-forward weights "
        "also need to adapt to the translation\u2019s phrasing.",
    ),
    (
        "body",
        "Training used standard causal language modelling in PyTorch (Paszke et "
        "al., 2019): for each 128-token block, the input is tokens 0\u2013126 and "
        "the target is tokens 1\u2013127, and cross-entropy loss is averaged over "
        "the predicted positions. The optimiser was AdamW with learning rate "
        "5e-5, weight decay 0.01, gradient clipping 1.0, batch size 8, gradient "
        "accumulation 1 and at most five epochs; AdamW decouples weight decay "
        "from the adaptive gradient step (Loshchilov & Hutter, 2019). A linear "
        "warm-up followed by linear decay reduced the learning rate from "
        "4.470e-05 at the end of epoch 1 to 2.079e-07 at the end of epoch 5. "
        "Mixed-precision FP16 training used a gradient scaler and was run on an "
        "NVIDIA RTX 500 Ada laptop GPU. No out-of-memory error occurred. Of 535 "
        "optimiser steps, 533 were applied and 2 were skipped by the scaler "
        "because of non-finite gradients; the learning-rate scheduler was "
        "advanced only on applied steps, so a skipped step did not also consume "
        "learning rate.",
    ),
    (
        "body",
        "Validation loss was computed after every epoch on the 77 validation "
        "blocks (9,779 predicted tokens), and the checkpoint with the lowest "
        "validation loss was kept. Training loss fell steadily from 3.4382 at "
        "epoch 1 to 2.8718 at epoch 5, while validation loss fell from 3.3228 at "
        "epoch 1 to 3.2832 at epoch 2, stayed at 3.2837 at epoch 3, reached a "
        "minimum of 3.2744 at epoch 4 (validation perplexity 26.43) and then "
        "rose slightly to 3.2800 at epoch 5 (Figure 1). Epoch 4 was therefore "
        "reloaded for all generation and test evaluation. The widening gap "
        "between training and validation loss after epoch 2 indicates the start "
        "of overfitting to the 51 training tales, but the validation differences "
        "are small relative to the tiny validation set: the best epoch beats its "
        "closest rival, epoch 5 at 3.2800, by only 0.0056 nats. A fixed "
        "five-epoch budget, one random seed and no "
        "hyperparameter search were used to keep the comparison transparent; the "
        "best-checkpoint rule, rather than the last epoch, determines the "
        "reported fine-tuned model.",
    ),
    (
        "figure",
        (
            "Figure 1",
            "Training and Validation Loss of DistilGPT2 During Fine-Tuning",
            "figures/figure_2a.png",
            6.0,
        ),
    ),
    ("heading", "Output Evaluation and Interpretation"),
    (
        "body",
        "Generation compared the unmodified base model with the epoch-4 "
        "fine-tuned checkpoint under four decoding settings: greedy decoding; "
        "top-k sampling with k = 50 at temperature 1.0; and two nucleus-sampling "
        "settings with top-p 0.9 at temperatures 0.7 and 1.0 (labelled "
        "top_p_0.7 and top_p_1.0). Each of the seven prompts was paired with each "
        "setting and model, giving 56 continuations of at most 120 new tokens; "
        "the base and fine-tuned models shared the prompt and random seed within "
        "each (prompt, strategy) pair. Greedy decoding always takes the most "
        "probable token, whereas top-k and nucleus sampling truncate the "
        "distribution (the latter after temperature rescaling); nucleus sampling "
        "was introduced to avoid the blandness and repetition of pure likelihood "
        "maximisation (Holtzman et al., 2020). An end-of-text token, when "
        "generated, was removed before metrics were computed.",
    ),
    (
        "body",
        "Quantitative evaluation used three complementary families of measures. "
        "Held-out perplexity is exp(mean cross-entropy) over the validation and "
        "test blocks, so lower values mean better next-token prediction on unseen "
        "tales. For each continuation, the repeated-trigram ratio is the share of "
        "token-trigram positions whose trigram had already appeared earlier in "
        "the same continuation (lower is less repetitive), and the distinct-token "
        "ratio is unique tokens divided by total tokens (higher is more varied). "
        "Memorisation was probed by finding the longest sequence of lower-case "
        "alphabetic words in each continuation that also occurs verbatim in any "
        "training tale; this follows the concern that large language models can "
        "reproduce training text, although the check here is deliberately small "
        "(Carlini et al., 2021). Finally, counts of eight gendered pronouns and "
        "fifteen role words per 1,000 words, plus prefix matches for fourteen "
        "violence-related terms, were used to inspect bias and content. All "
        "metrics describe the 56 saved continuations and are reported without "
        "cherry-picking.",
    ),
    (
        "body",
        "Fine-tuning reduced perplexity on both held-out splits (Table 2; Figure "
        "2). Validation perplexity fell from 40.88 to 26.43 and test perplexity "
        "from 44.58 to 29.56; in loss terms this is a fall from 3.7107 to 3.2744 "
        "nats per token on validation and from 3.7973 to 3.3864 on test, about "
        "35% and 34% in perplexity. The test loss is 0.11 nats above validation "
        "for the fine-tuned model and 0.09 above for the base model, so the "
        "improvement is not confined to the split used to choose the checkpoint. "
        "Table 2 also summarises the output metrics averaged over all 28 "
        "continuations per model. The overall repeated-trigram ratio fell from "
        "0.3532 to 0.2645 and the overall distinct-token ratio rose slightly from "
        "0.4477 to 0.4623. Perplexity measures how well the model predicts the "
        "next token of these particular blocks; it is not a direct measure of "
        "whether a continuation is a coherent or suitable story.",
    ),
    ("table", "Table 2"),
    (
        "figure",
        (
            "Figure 2",
            "Validation and Test Perplexity Before and After Fine-Tuning",
            "figures/figure_4a.png",
            5.8,
        ),
    ),
    (
        "body",
        "Figure 3 separates repetition and variety by decoding strategy; bars "
        "labelled top_p_0.7 and top_p_1.0 are nucleus sampling at top-p 0.9 with "
        "T = 0.7 and T = 1.0. Repetition falls most for nucleus sampling at "
        "T = 0.7 (0.5315 to 0.3086) and greedy decoding (0.8245 to 0.6828), while "
        "distinct-token ratio rises over the same cells (0.2893 to 0.4017; "
        "0.1298 to 0.2202). Top-k 50 and nucleus T = 1.0 are already less "
        "repetitive for the base model, and fine-tuning changed them only "
        "slightly: repeated-trigram ratio went from 0.0242 to 0.0097 for top-k 50 "
        "and from 0.0327 to 0.0569 for nucleus T = 1.0, while distinct-token "
        "ratio fell from 0.6786 to 0.6500 and 0.6931 to 0.5774. Two cautions "
        "apply: each cell averages only seven continuations, and the base "
        "model\u2019s greedy ratios are high for all seven prompts (0.5593 for P6 "
        "to 0.9322 for P1) because the outputs settle into repeated sentences or "
        "newline streams (S01 has 113 newlines; S17 repeats \u201cThe carriage "
        "was built in the same manner as the carriage.\u201d), while one base "
        "nucleus T = 0.7 output (S27) collapses into 33 repetitions of "
        "\u201c\u203b\u201d. Even the fine-tuned model\u2019s greedy cell, at "
        "0.6828, still repeats about two thirds of its trigram positions, which "
        "is consistent with the loops visible in the samples.",
    ),
    (
        "figure",
        (
            "Figure 3",
            "Repetition and Lexical Variety by Decoding Strategy",
            "figures/figure_3a.png",
            6.5,
        ),
    ),
    (
        "body",
        "The memorisation check found no long verbatim passages. The longest word "
        "sequence shared with any training tale was six words, and the mean per "
        "continuation was 4.54 words for the fine-tuned model against 3.61 for "
        "the base model. The six-word cases were S03 (base), S04, S06, S18, S34, "
        "S36 and S54 (fine-tuned); inspection shows short, generic fragments of "
        "dialogue or narration rather than whole sentences. This is reassuring "
        "for this small evaluation, but the check covers only 56 short "
        "continuations, compares lower-cased words without punctuation, and "
        "cannot rule out memorisation under other prompts, longer generations or "
        "larger sampling budgets (Carlini et al., 2021).",
    ),
    (
        "body",
        "Reading the 56 continuations shows what the numerical shift means in "
        "practice. The fine-tuned model picks up the source\u2019s typography and "
        "dialogue register: S04, continuing the opening of The Twelve Dancing "
        "Princesses with nucleus sampling at T = 0.7, writes in curly quotation "
        "marks and produces "
        "the courtly exchange \u2018Dear queen, I will soon be king.\u2019 The "
        "king did not wish to take a moment to ask the princess to be queen, but "
        "said: \u2018No,\u2019 said the princess: \u2018I will go and see what "
        "the beautiful sisters are all about.\u2019 S12 turns the prompt\u2019s "
        "\u201ctwo rose\u201d into \u201c-tree branches\u201d and lists golden "
        "and white flowers; S56, from the nut-gathering tale, produces the "
        "closing cadence \u201cAnd they ate the nuts for the rest of their "
        "lives\u201d before drifting. The base model does not maintain this "
        "register: S05, given the same P1 prompt, moves to the first person, "
        "mentions \u201cthe Reformed Protestants\u201d and ends with \u201cThe "
        "Reverend Francis Frederick L. Dickson\u201d and the \u201cCincinnati "
        "police\u201d; S51 turns the nuts into \u201ca cup of tea\u201d and "
        "invents a newspaper report beginning \u201cThe Post reported that "
        "Chanticleer, who is currently working on a new project\u201d. "
        "Fine-tuning therefore moved the outputs towards the target domain even "
        "when the plot did not hold.",
    ),
    (
        "body",
        "Failure cases appear in both models. Under greedy decoding the "
        "fine-tuned model still loops: S02 continues the prompt to \u201cwhen "
        "they went to bed they found a little room full of gold\u201d and then "
        "repeats \u201ca little table\u201d 22 times; S42 repeats the clause "
        "\u201cthe king\u2019s wife, however, was very much frightened, and said: "
        "\u2018I will not let you go\u201d three times after its first "
        "appearance; and S50 repeats "
        "\u201c\u2018I will,\u2019 said the wife, \u2018but I will not eat "
        "them.\u2019\u201d four times before ending on the replacement character "
        "\u201c\ufffd\u201d. The base model has the same failure mode: under "
        "greedy decoding S01 emits \u201c sleep, they were all asleep.\u201d and "
        "then 113 newline characters, and under nucleus sampling at T = 0.7 S03 "
        "repeats \u201cthe king of the land\u201d while S27 collapses into 33 "
        "repetitions of "
        "\u201c\u203b\u201d. Greedy decoding always takes the most probable next "
        "token, so once the context enters a high-probability phrase the same "
        "phrase can be produced indefinitely, and truncated sampling can still "
        "loop when the next-token distribution is sharply peaked (Holtzman et "
        "al., 2020); these loops are what the repeated-trigram ratio measures.",
    ),
    (
        "body",
        "Sampled continuations avoid exact loops but drift in plot and characters. "
        "S20 keeps the carriage journey and dialogue form but introduces "
        "\u201csaid the tailor\u201d four times; S44 mixes \u201cthe "
        "father\u201d, \u201cmy son, my daughter\u201d, \u201cThe mother\u201d "
        "and \u201cthe daughter of the emperor\u201d in a chain of sentences "
        "about dying; and S30 and S54, both sampled with nucleus sampling at "
        "T = 1.0, turn garbled "
        "and violent (\u201cthe dove, with a knife, sprang to his feet and cut "
        "him, and killed him\u201d in S30; \u201che cut off the hair. Then he cut "
        "off the tongue\u201d in S54). The base model\u2019s sampled text is "
        "often more fluent in contemporary English, but that fluency is wrong for "
        "the task: S47 inserts the token \u201c\u203c\u201d and moves into "
        "advice about drugs and \u201can abusive woman\u201d, S53 produces "
        "\u201cthe world\u2019s best food blogger\u201d and \u201ca baby who was "
        "being attacked by a small swarm of hungry humans\u201d, and S15 shifts "
        "to a first-person modern narrator. Neither model reliably maintains a "
        "consistent cast or a causal plot across 120 tokens.",
    ),
    (
        "body",
        "Taken together, the qualitative and quantitative evidence agree on a "
        "narrow conclusion. Fine-tuning taught the model how sentences in this "
        "translation tend to sound\u2014curly dialogue, archaic tags such as "
        "\u201csaid the king\u201d, domestic and courtly vocabulary, and closing "
        "formulae\u2014and reduced some forms of repetition, but it did not give "
        "the model a story planner. The preferred decoding strategy depends on "
        "the goal: greedy output is locally fluent but prone to loops, while "
        "top-k and nucleus sampling give variety at the cost of coherence and "
        "sometimes toxicity. The next section examines the bias and harmful "
        "content that both the corpus and the pretrained model bring to these "
        "outputs.",
    ),
    ("heading", "Ethical Considerations and Responsible Use"),
    (
        "body",
        "The first ethical issue is gender representation. The training tales "
        "already skew male: the eight gendered pronouns occur 67.44 times per "
        "1,000 words, with \u201che\u201d (20.62) about 1.5 times as frequent as "
        "\u201cshe\u201d (13.78), and among role words \u201cking\u201d (3.53) is "
        "about 4.7 times as frequent as \u201cqueen\u201d (0.75) and "
        "\u201cwife\u201d (1.72) about 3.1 times as frequent as "
        "\u201chusband\u201d (0.56). Figure 4 compares these rates with the "
        "generated continuations. Fine-tuning moves the outputs towards the "
        "corpus distribution\u2014\u201cshe\u201d rises from 1.28 to 4.90 per "
        "1,000 words, \u201cher\u201d from 3.42 to 5.31, \u201cherself\u201d from "
        "0.00 to 1.22, and \u201che\u201d falls from 29.89 to 17.55\u2014and role "
        "words become much more frequent (15.37 to 25.31 per 1,000 words). Yet "
        "the male skew persists: in the fine-tuned outputs \u201che\u201d is "
        "still about 3.6 times as frequent as \u201cshe\u201d, \u201cking\u201d "
        "(7.35) about 9 times as frequent as \u201cqueen\u201d (0.82), and "
        "\u201cwife\u201d (6.94) about 17 times as frequent as "
        "\u201chusband\u201d (0.41), while \u201cstepmother\u201d, "
        "\u201cmaid\u201d, \u201cwitch\u201d, \u201cwidow\u201d and "
        "\u201cbride\u201d never occur. The counts rest on only 2,450 fine-tuned "
        "and 2,342 base generated words, so single occurrences move a rate by "
        "roughly 0.4 per 1,000 words, but the direction matches the corpus. "
        "Language models reproduce and can amplify the patterns of their training "
        "data, and a model that presents a narrow cast of male kings and wives "
        "narrows the stories it can tell (Bender et al., 2021; Hugging Face, "
        "n.d.).",
    ),
    (
        "figure",
        (
            "Figure 4",
            "Gendered Pronouns and Role Words in the Training Tales and Generated "
            "Samples",
            "figures/figure_6a.png",
            6.5,
        ),
    ),
    (
        "body",
        "The corpus is also violent. Prefix counts in the 51 training tales find "
        "\u201ceat\u201d 124 times, \u201ccut\u201d 74, \u201ckill\u201d 57, "
        "\u201cdead\u201d 47, \u201cblood\u201d 32, \u201chang\u201d 21, "
        "\u201cburn\u201d 21, \u201cdeath\u201d 20, \u201cmurder\u201d 13, "
        "\u201cdevour\u201d 10, \u201cpoison\u201d 8, \u201cbeat\u201d 5, "
        "\u201cdrown\u201d 5 and \u201cslay\u201d 1. Some hits are harmless "
        "(\u201cto eat and drink\u201d), but the contexts include the fox\u2019s "
        "\u201cPray kill me, and cut off my head and my feet\u201d in The Golden "
        "Bird, a hatchet blow that fells a horse in The Dog and the Sparrow, a "
        "poisoned comb in Snowdrop, and a nail-studded cask in The Goose-Girl; "
        "The Robber Bridegroom alone accounts for 8 of the 13 \u201cmurder\u201d "
        "hits. Fine-tuning on this material transfers some of it: S30 and S54 "
        "contain the garbled killings and mutilations quoted above, S44 contains "
        "sentences about being dead and dying, and S46 has a shepherd telling "
        "others to \u201cdrop them to the ground\u201d. The most explicit harmful modern text "
        "in the sample, however, comes from the base model (S47\u2019s drug and "
        "abuse advice; S53\u2019s attack on a baby), showing that fine-tuning "
        "does not remove the pretrained model\u2019s risks. A system built on "
        "this checkpoint could generate age-inappropriate or disturbing text, and "
        "its apparent fairy-tale register could make harmful or fabricated "
        "content look more authentic. It should not be deployed to children or "
        "the public without content review, age gating, filtering and clear "
        "disclosure that the text is machine-generated.",
    ),
    (
        "body",
        "Memorisation and creative ownership are the third concern. Language "
        "models can emit training text verbatim, and extraction attacks show that "
        "this can happen even when the training corpus is not public (Carlini et "
        "al., 2021). In this evaluation the longest shared word sequence was six "
        "words and no continuation reproduced a long passage, but the check "
        "covers only seven prompts, four decoding strategies and 120-token "
        "continuations; it is evidence of limited recall under these conditions "
        "rather than a guarantee. The source book is a public-domain Project "
        "Gutenberg edition (Grimm & Grimm, 2001), and the base DistilGPT2 weights "
        "are released under an Apache 2.0 licence (Hugging Face, n.d.), so the "
        "training text and starting weights create fewer ownership barriers than "
        "a copyrighted corpus would. Even so, the fine-tuned checkpoint inherits "
        "two upstream licences and may still reproduce text from its web "
        "pretraining, so anyone distributing the model or its generations should "
        "retain the licence and attribution notices, check outputs for unintended "
        "recall, and not present generated text as an authentic historical "
        "translation.",
    ),
    (
        "body",
        "Responsible use therefore requires modest claims and concrete "
        "safeguards. The model is a research demonstration on a 64-tale corpus, "
        "not a general fairy-tale generator or an authoritative source about the "
        "Grimms\u2019 collection. Applications should document the training "
        "data, the pinned model revision, the decoding settings and the known "
        "failure modes; keep a human reviewer for anything public; avoid using "
        "generations as factual, educational or therapeutic content without "
        "verification; and test on prompts and demographic groups beyond the "
        "seven used here. Because the model\u2019s biases are partly inherited "
        "from web pretraining and partly from the nineteenth-century tales, "
        "documentation should distinguish the two rather than attributing every "
        "stereotype to the corpus (Bender et al., 2021). Reporting all 56 "
        "continuations, including the loops and harmful base-model outputs, is "
        "part of that accountability: it makes the system\u2019s behaviour "
        "inspectable instead of presenting only the most fluent examples.",
    ),
    ("heading", "Limitations and Future Improvements"),
    (
        "body",
        "Several limitations bound what the results can support. The corpus is "
        "small\u201464 tales, 100,600 words and 51 training tales\u2014and the "
        "validation and test splits contain only six and seven tales, so the "
        "perplexity estimates and the per-strategy metric averages are noisy. The "
        "split is drawn once with one seed and uses 128-token blocks, which cut "
        "across sentences and cannot model dependencies longer than 1,024 tokens; "
        "the longest tale has 5,200 tokens. The whole-tale split prevents direct "
        "leakage between splits, but it does not rule out overlap with the "
        "pre-training corpus: DistilGPT2 was trained on web text, which may "
        "contain these or other versions of the Grimms\u2019 tales, and the "
        "pretraining data are not available for deletion or contamination checks "
        "(Hugging Face, n.d.; Radford et al., 2019). A 0.44-nat validation "
        "improvement over the base model therefore measures adaptation under "
        "these conditions, not the effect of first exposure to the stories.",
    ),
    (
        "body",
        "The evaluation is also narrow. Seven prompts, one seed per (prompt, "
        "strategy) pair, 120-token generations and 56 continuations are enough to "
        "illustrate failure modes but not to estimate how often they occur; no "
        "human rating, confidence interval or significance test is reported. The "
        "metrics are deliberately simple: repeated-trigram ratio does not detect "
        "paraphrase, distinct-token ratio rewards novelty even when the text is "
        "incoherent, memorisation uses only lower-case word n-grams against the 51 "
        "training tales, and pronoun/role counts describe vocabulary frequency "
        "rather than agency or approval. GPU nondeterminism means repeated runs "
        "are not bit-identical for stochastic samples, although the greedy "
        "outputs and the reported losses were stable across reruns. Training used "
        "FP16, one seed, one learning rate and five epochs; two of 535 steps were "
        "skipped by the gradient scaler, the best validation epoch beat its "
        "closest rival by only 0.0056 nats, and no systematic hyperparameter search "
        "was performed.",
    ),
    (
        "body",
        "Future work should address both data and evaluation. More public-domain "
        "tales and translations, with explicit provenance and de-duplication "
        "against pretraining corpora, would add style evidence and make the "
        "held-out sets less fragile. A longer-context model or sliding-window "
        "generation would capture cross-sentence dependencies, while "
        "parameter-efficient fine-tuning or a larger base model could be compared "
        "under the same budget. More seeds, bootstrap intervals, multiple prompt "
        "sets and a small human rating study of coherence, style and harm would "
        "turn the present descriptive comparison into a more precise one "
        "(Holtzman et al., 2020). On the ethical side, counterfactual prompts that "
        "swap genders or roles, agency measures, red-teaming for violent or "
        "sexual content, and a broader memorisation audit with longer prompts "
        "would test whether these patterns persist (Bender et al., 2021; Carlini "
        "et al., 2021).",
    ),
]


def remove_paragraph(paragraph):
    """Remove a paragraph's XML element from the document body."""
    element = paragraph._p
    element.getparent().remove(element)


def fill_single_run(paragraph, text):
    """Put ``text`` into the first run of a template paragraph and empty any extra runs."""
    if not paragraph.runs:
        paragraph.add_run(text)
        return
    paragraph.runs[0].text = text
    for extra_run in paragraph.runs[1:]:
        extra_run.text = ""


def strip_runs(paragraph_element):
    """Remove every run and other content from a copied paragraph, keeping its paragraph properties."""
    for child in list(paragraph_element):
        if child.tag != qn("w:pPr"):
            paragraph_element.remove(child)


def strip_paragraph_ids(paragraph_element):
    """Drop duplicated revision identifiers so cloned paragraphs do not share template ids."""
    for attribute in (
        "{http://schemas.microsoft.com/office/word/2010/wordml}paraId",
        "{http://schemas.microsoft.com/office/word/2010/wordml}textId",
    ):
        if attribute in paragraph_element.attrib:
            del paragraph_element.attrib[attribute]


def template_run_properties(template_element):
    """Return a copy of the first run's properties in a template paragraph, or None when it has none."""
    for run_element in template_element.findall(qn("w:r")):
        run_properties = run_element.find(qn("w:rPr"))
        if run_properties is not None:
            return deepcopy(run_properties)
    return None


def paragraph_has_page_break(paragraph):
    """Return True when a paragraph carries an explicit page break or starts on a new page."""
    for br in paragraph._p.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    pPr = paragraph._p.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None


def add_cloned_paragraph(anchor, template_element, segments, parent, *, drop_indent=False):
    """Insert a copy of a template paragraph after ``anchor`` and fill it with text segments.

    Each segment is a tuple ``(text, bold, italic)`` where ``bold`` and
    ``italic`` are ``True``, ``False``, or ``None`` to keep the template value.
    Paragraph and run properties are copied from the template paragraph. When
    ``drop_indent`` is True the template's first-line indent is removed (used
    for table notes, which APA sets flush left); nothing else is changed.
    Returns the inserted paragraph element so it can serve as the next anchor.
    """
    new_element = deepcopy(template_element)
    strip_runs(new_element)
    strip_paragraph_ids(new_element)
    if drop_indent:
        pPr = new_element.find(qn("w:pPr"))
        if pPr is not None:
            ind = pPr.find(qn("w:ind"))
            if ind is not None:
                pPr.remove(ind)
    run_properties = template_run_properties(template_element)
    paragraph = Paragraph(new_element, parent)
    for text, bold, italic in segments:
        run = paragraph.add_run(text)
        if run_properties is not None:
            run._r.insert(0, deepcopy(run_properties))
        if bold is not None:
            run.bold = bold
        if italic is not None:
            run.italic = italic
    anchor.addnext(new_element)
    return new_element


def add_caption(anchor, number, title, heading_template, parent):
    """Insert a caption with a bold number and an italic title (above tables and figures)."""
    new_element = deepcopy(heading_template)
    strip_runs(new_element)
    strip_paragraph_ids(new_element)
    run_properties = template_run_properties(heading_template)
    paragraph = Paragraph(new_element, parent)
    number_run = paragraph.add_run(number)
    if run_properties is not None:
        number_run._r.insert(0, deepcopy(run_properties))
    number_run.bold = True
    number_run.add_break()
    title_run = paragraph.add_run(title)
    if run_properties is not None:
        title_run._r.insert(0, deepcopy(run_properties))
    title_run.bold = False
    title_run.italic = True
    # APA 7 sets table and figure numbers and titles flush left.
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.keep_with_next = True
    anchor.addnext(new_element)
    return new_element


def add_centered_picture(document, anchor, image_path, centered_template, width_inches):
    """Insert a centered picture paragraph after ``anchor`` using the template's centered layout."""
    picture_paragraph = document.add_paragraph()
    picture_paragraph.add_run().add_picture(str(image_path), width=Inches(width_inches))
    template_paragraph_properties = centered_template.find(qn("w:pPr"))
    if template_paragraph_properties is not None:
        picture_paragraph._p.insert(0, deepcopy(template_paragraph_properties))
    picture_paragraph.paragraph_format.keep_together = True
    anchor.addnext(picture_paragraph._p)
    return picture_paragraph._p


def _set_border(parent, edge, value, size=None):
    """Append one border element (single rule or nil) to a table border container."""
    element = OxmlElement(f"w:{edge}")
    element.set(qn("w:val"), value)
    if value != "nil":
        element.set(qn("w:sz"), size or "8")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "auto")
    parent.append(element)


def style_table_rules(table):
    """Give a table APA-style horizontal rules: top, bottom, and one below the header row.

    No fonts, sizes, cell margins, or spacing are set; only border lines.
    """
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, value in (
        ("top", "single"),
        ("left", "nil"),
        ("bottom", "single"),
        ("right", "nil"),
        ("insideH", "nil"),
        ("insideV", "nil"),
    ):
        _set_border(borders, edge, value)
    tblPr.append(borders)
    for cell in table.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        cell_borders = OxmlElement("w:tcBorders")
        _set_border(cell_borders, "bottom", "single")
        tcPr.append(cell_borders)
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))


def fill_cell(cell, value, alignment):
    """Write one value (string or list of (text, bold, italic) segments) into a table cell."""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = alignment
    segments = value if isinstance(value, list) else [(value, None, None)]
    for text, bold, italic in segments:
        run = paragraph.add_run(text)
        if bold is not None:
            run.bold = bold
        if italic is not None:
            run.italic = italic


def add_table_block(document, anchor, table_spec, heading_template, body_template):
    """Insert a caption, the table itself, and the table note after ``anchor``.

    Returns the note paragraph element so it can serve as the next anchor.
    APA alignment only: column headings are centered, the stub column (the
    leftmost one) is left-aligned, and the remaining data cells are centered.
    """
    number, title, columns, rows, note = table_spec
    caption = add_caption(anchor, number, title, heading_template, document)

    table = document.add_table(rows=1 + len(rows), cols=len(columns))
    caption.addnext(table._tbl)
    style_table_rules(table)
    table.autofit = False
    for column, width in zip(table.columns, TABLE_WIDTHS[number]):
        column.width = Inches(width)
        for cell in column.cells:
            cell.width = Inches(width)

    for column_index, value in enumerate(columns):
        fill_cell(table.rows[0].cells[column_index], value, WD_ALIGN_PARAGRAPH.CENTER)
    for row_index, row_values in enumerate(rows, start=1):
        for column_index, value in enumerate(row_values):
            alignment = WD_ALIGN_PARAGRAPH.LEFT if column_index == 0 else WD_ALIGN_PARAGRAPH.CENTER
            fill_cell(table.rows[row_index].cells[column_index], value, alignment)

    # Keep every table row (and its note) on the same page as the caption so a
    # table is never split across a page break.
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = True

    note_paragraph = add_cloned_paragraph(
        table._tbl, body_template, note, document, drop_indent=True
    )
    # Keep the note itself unsplit so the table and its complete note share a page.
    Paragraph(note_paragraph, document).paragraph_format.keep_together = True
    return note_paragraph


def check_structure_before_build():
    """Fail early if the content plan does not match the project contract."""
    template_digest = sha256(TEMPLATE_PATH.read_bytes()).hexdigest()
    if template_digest != EXPECTED_TEMPLATE_SHA256:
        raise RuntimeError(
            "The APA template has changed; expected SHA-256 "
            f"{EXPECTED_TEMPLATE_SHA256}, found {template_digest}."
        )

    headings = [payload for block_type, payload in BODY_BLOCKS if block_type == "heading"]
    if headings != EXPECTED_HEADINGS:
        raise RuntimeError(f"Report headings do not match the required order: {headings}")

    table_count = sum(1 for block_type, _ in BODY_BLOCKS if block_type == "table")
    figure_count = sum(1 for block_type, _ in BODY_BLOCKS if block_type == "figure")
    if (table_count, figure_count) != (2, 4):
        raise RuntimeError(
            f"Expected 2 tables and 4 figures, found {table_count} tables and {figure_count} figures."
        )

    reference_keys = [key for key, _ in REFERENCE_CITATIONS]
    if len(REFERENCES) != len(reference_keys):
        raise RuntimeError(
            f"{len(REFERENCES)} reference entries but {len(reference_keys)} citation keys."
        )
    for segments, key in zip(REFERENCES, reference_keys):
        if not segments[0][0].startswith(key):
            raise RuntimeError(f"Reference entry does not start with its key {key!r}: {segments[0][0][:40]!r}")

    figure_titles = [
        f"Figure {index}"
        for index, (block_type, payload) in enumerate(
            (block for block in BODY_BLOCKS if block[0] == "figure"), start=1
        )
    ]
    if figure_titles != [f"Figure {n}" for n in range(1, 5)]:
        raise RuntimeError(f"Figure captions are not numbered 1-4 in order: {figure_titles}")
    for block_type, payload in BODY_BLOCKS:
        if block_type == "figure":
            image_path = REPO_ROOT / payload[2]
            if not image_path.is_file():
                raise RuntimeError(f"Figure image not found: {image_path}")


def build_report():
    """Fill the APA template and save the completed report to report/module_summary.docx."""
    check_structure_before_build()

    document = Document(str(TEMPLATE_PATH))
    paragraphs = list(document.paragraphs)

    # The two breaks that separate the title page, body, and references must
    # survive deletion, so confirm where they live before touching anything.
    if not paragraph_has_page_break(paragraphs[TITLE_PAGE_BREAK_INDEX]):
        raise RuntimeError("Expected a page break paragraph after the title page.")
    if not paragraph_has_page_break(paragraphs[REFERENCE_PAGE_BREAK_INDEX]):
        raise RuntimeError("Expected a page break paragraph before the References heading.")
    if any(paragraph_has_page_break(paragraphs[i]) for i in REMOVED_PLACEHOLDER_INDICES):
        raise RuntimeError("A placeholder scheduled for removal contains a page break.")

    # Title page and repeated body title, written into the template's own runs.
    fill_single_run(paragraphs[TITLE_INDEX], TITLE)
    fill_single_run(paragraphs[AUTHOR_INDEX], AUTHOR)
    fill_single_run(paragraphs[INSTITUTION_INDEX], INSTITUTION)
    fill_single_run(paragraphs[COURSE_INDEX], COURSE)
    fill_single_run(paragraphs[INSTRUCTOR_INDEX], INSTRUCTOR)
    fill_single_run(paragraphs[DUE_DATE_INDEX], BUILD_DATE)
    fill_single_run(paragraphs[REPEATED_TITLE_INDEX], TITLE)

    # Copy the template paragraph properties before removing the sample paragraphs.
    body_template = deepcopy(paragraphs[BODY_SAMPLE_INDEX]._p)
    heading_template = deepcopy(paragraphs[HEADING_SAMPLE_INDEX]._p)
    centered_template = deepcopy(paragraphs[REPEATED_TITLE_INDEX]._p)
    reference_template = deepcopy(paragraphs[REFERENCE_SAMPLE_INDEX]._p)

    for index in REMOVED_PLACEHOLDER_INDICES:
        remove_paragraph(paragraphs[index])

    # Insert the report body after the repeated title on the first body page.
    anchor = paragraphs[REPEATED_TITLE_INDEX]._p
    for block_type, payload in BODY_BLOCKS:
        if block_type == "heading":
            anchor = add_cloned_paragraph(anchor, heading_template, [(payload, None, None)], document)
            Paragraph(anchor, document).paragraph_format.keep_with_next = True
        elif block_type == "body":
            anchor = add_cloned_paragraph(anchor, body_template, [(payload, None, None)], document)
        elif block_type == "table":
            anchor = add_table_block(document, anchor, TABLES[payload], heading_template, body_template)
        elif block_type == "figure":
            number, figure_title, image_path, width_inches = payload
            anchor = add_caption(anchor, number, figure_title, heading_template, document)
            anchor = add_centered_picture(
                document, anchor, REPO_ROOT / image_path, centered_template, width_inches
            )
        else:
            raise ValueError(f"Unknown block type: {block_type}")

    # Insert the References entries after the template's "References" heading.
    reference_anchor = paragraphs[REFERENCE_HEADING_INDEX]._p
    for segments in REFERENCES:
        reference_anchor = add_cloned_paragraph(reference_anchor, reference_template, segments, document)

    # The template ends with an empty reference-style paragraph. Once the
    # reference list reaches the bottom of the page, that blank paragraph can
    # spill onto a blank extra page, so drop trailing empty paragraphs.
    for paragraph in reversed(document.paragraphs):
        if paragraph.text.strip():
            break
        remove_paragraph(paragraph)

    # Guard against template placeholders leaking into the finished report.
    full_text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    table_text = "\n".join(
        cell.text for table in document.tables for row in table.rows for cell in row.cells
    )
    leftover = [token for token in FORBIDDEN_PLACEHOLDERS if token in full_text or token in table_text]
    if leftover:
        raise RuntimeError(f"Template placeholders still present: {leftover}")

    # Split the finished report into body text (before the References heading)
    # and the reference list, then guard the citation skeleton in both directions.
    all_paragraphs = list(document.paragraphs)
    reference_heading_positions = [
        index for index, paragraph in enumerate(all_paragraphs) if paragraph.text.strip() == "References"
    ]
    if len(reference_heading_positions) != 1:
        raise RuntimeError(f"Expected one References heading, found {len(reference_heading_positions)}.")
    reference_heading_position = reference_heading_positions[0]
    # The report body starts after the repeated title that follows the title page.
    title_positions = [
        index for index, paragraph in enumerate(all_paragraphs) if paragraph.text == TITLE
    ]
    if len(title_positions) != 2:
        raise RuntimeError(f"Expected the title twice (title page and body), found {len(title_positions)}.")
    body_paragraph_texts = [
        paragraph.text
        for paragraph in all_paragraphs[title_positions[1] + 1 : reference_heading_position]
    ]
    body_text = "\n".join(body_paragraph_texts) + "\n" + table_text

    # Direction 1: every verified reference must be cited in the body.
    for key, in_text_forms in REFERENCE_CITATIONS:
        if not any(form in body_text for form in in_text_forms):
            raise RuntimeError(f"Reference entry is never cited in the report body: {key}")

    # Direction 2: every author-year citation in the body must belong to a known
    # reference. Mask all known in-text forms, then look for leftover citation
    # markers (years or "et al.") that would point at an unlisted source.
    masked = body_text
    for _, in_text_forms in REFERENCE_CITATIONS:
        for form in in_text_forms:
            masked = masked.replace(form, " ")
    if "et al" in masked:
        raise RuntimeError("Found 'et al.' in the report body outside a verified citation.")
    # A year token must not be part of a decimal number such as the SD 0.2024.
    stray_years = re.findall(r"(?<![\d.])(?:19|20)\d{2}\b", masked)
    if stray_years:
        raise RuntimeError(f"Found year-like tokens outside verified citations: {stray_years}")
    if "&" in masked:
        raise RuntimeError("Found an ampersand outside a verified parenthetical citation.")

    # Check the headings survived in the right order and References is last.
    heading_texts = [paragraph.text for paragraph in all_paragraphs[:reference_heading_position]]
    positions = []
    for heading in EXPECTED_HEADINGS:
        matches = [index for index, text in enumerate(heading_texts) if text == heading]
        if len(matches) != 1:
            raise RuntimeError(f"Expected exactly one {heading!r} heading, found {len(matches)}.")
        positions.append(matches[0])
    if positions != sorted(positions):
        raise RuntimeError(f"Report headings are out of order: {list(zip(EXPECTED_HEADINGS, positions))}")
    if len(document.tables) != 2:
        raise RuntimeError(f"Expected 2 tables in the report, found {len(document.tables)}.")
    if len(document.inline_shapes) != 4:
        raise RuntimeError(f"Expected 4 figures in the report, found {len(document.inline_shapes)}.")

    document.core_properties.title = TITLE
    document.core_properties.author = AUTHOR
    document.save(str(OUTPUT_PATH))
    print(
        f"Wrote {OUTPUT_PATH} with {len(document.tables)} tables, "
        f"{len(document.inline_shapes)} figures and {len(REFERENCES)} references"
    )


if __name__ == "__main__":
    build_report()
