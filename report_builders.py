"""
TranslateMe Report Content Builders for Chapters 4 through 8 and References.
"""

import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from pathlib import Path

FIG_DIR = Path("report_figures")

# ---------------------------------------------------------------------------
# CHAPTER 4: DESIGN AND METHODOLOGY
# ---------------------------------------------------------------------------

def build_chapter_4(doc, h):
    """Chapter 4: Design and Methodology (~9-10 pages)."""
    h["add_chapter_title"](doc, 4, "Design and Methodology")

    h["add_section_heading"](doc, "4.1", "Unified Multilingual Sequence-to-Sequence Formulation")
    h["add_p"](doc, "TranslateMe models any-to-any multilingual machine translation across the language set L = {en, hi, ta, te}—encompassing all |L|(|L| - 1) = 12 directed translation directions—within a single unified parameter vector theta. Given an input sequence of discrete source subword tokens x = (x_1, x_2, ..., x_S) belonging to source language L_src in vocabulary V, and a target language steering token c_tgt in {<2en>, <2hi>, <2ta>, <2te>}, the conditional probability of the target sequence y = (y_1, y_2, ..., y_T) in target language L_tgt is factorized autoregressively via the chain rule of probability:")

    h["add_equation"](doc, "P(y | x, c_tgt; theta) = Prod_{t=1}^{T} P(y_t | y_{<t}, c_tgt, x; theta)", "4.1")

    h["add_p"](doc, "where y_{<t} = (y_1, ..., y_{t-1}) denotes the prefix of previously generated target tokens, initialized with y_1 = <bos> (or the composite prefix [<bos>, c_tgt]) and terminating when y_T = <eos> is emitted.")

    h["add_p"](doc, "In our classical baseline prototype (Seq2SeqTransformer in ml_lab/custom_transformer/transformer.py), the direction steering tag c_tgt was prepended directly to the source sequence passed to the encoder, such that the encoder ingested [<bos>, c_tgt, x_1, ..., x_S, <eos>]. While functionally workable for shallow models, prepending c_tgt to the encoder forces the encoder to compute target-language-conditioned contextual representations. In our modern architecture (ModernSeq2SeqTransformer in ml_lab/custom_transformer/modern_transformer.py) and production serving pipeline (backend/app/services/custom_multilingual_service.py), we decoupled target steering: the encoder receives the pure source tokens x_enc = [<bos>, x_1, ..., x_S, <eos>] and builds an interlingual, language-universal representation space. Target language conditioning is enforced strictly as the decoder prefix [<bos>, c_tgt]. This architectural separation ensures that the deep 8-layer encoder acts as an objective multilingual text analyzer, while the causal decoder conditions every attention step on the desired target script, grammar, and morphological rules.")

    h["add_p"](doc, "During teacher-forced training, given a full target token sequence y = [<bos>, c_tgt, y_1, ..., y_L, <eos>], the decoder receives shifted input slice y_in = y[0 : L+2] and is trained to predict target labels y_out = y[1 : L+3], penalizing prediction errors via token-weighted cross-entropy loss.")

    h["add_section_heading"](doc, "4.2", "ByteLevel Multilingual Subword Tokenizer")
    h["add_p"](doc, "The tokenization subsystem (ml_lab/tokenizer/language_registry.py and multilingual_tokenizer.py) is responsible for converting raw Unicode strings across four distinct scripts into discrete integer sequences without relying on any external pretrained tokenizers or third-party web services.")

    h["add_subsection_heading"](doc, "4.2.1", "Unicode Normalization Form C (NFC) and ByteLevel Pre-Tokenization")
    h["add_p"](doc, "Indic scripts (Devanagari, Tamil, Telugu) frequently allow visually indistinguishable grapheme clusters to be encoded as either precomposed single Unicode characters or composite sequences consisting of a base consonant followed by combining vowel diacritics (matras), virama signs, or anusvara nasalization markers. If raw text contains inconsistent normalization forms, the Byte-Pair Encoding algorithm treats them as completely separate symbols, diluting vocabulary capacity. TranslateMe resolves this by executing mandatory Canonical Composition (NFC) normalization prior to subword segmentation:")

    h["add_equation"](doc, "s_tilde = NFC(strip(s))", "4.2")

    h["add_p"](doc, "Following NFC normalization, the string passes to a ByteLevel pre-tokenizer (pre_tokenizers.ByteLevel(add_prefix_space=False)) and ByteLevel decoder. By operating over the complete 256-byte alphabet, every possible UTF-8 byte sequence is guaranteed valid tokenization. If an extremely rare Indic ligature, archaic numeral, or special symbol is encountered that was not observed during BPE merge training, the tokenizer falls back smoothly to raw byte-level tokens, guaranteeing exactly 0.00% out-of-vocabulary (<unk>) failures.")

    h["add_subsection_heading"](doc, "4.2.2", "Vocabulary Evolution and Special Token Registry")
    h["add_p"](doc, "Across project development milestones, the shared vocabulary evolved through four empirical scale tiers: 2,000 subwords in the initial research prototype, 8,192 subwords in the 27.97M Kaggle baseline, 16,384 subwords in the TranslateMe-V2 blueprint, and 24,576 subwords in the production checkpoint (ml_lab/tokenizer/multilingual_tokenizer.json). The tokenizer is trained strictly on isolated training partitions to prevent evaluation leakage, reserving eight specialized control tokens:")

    h["add_equation"](doc, "S_tokens = [<pad>: 0,  <unk>: 1,  <bos>: 2,  <eos>: 3,  <2en>: 4,  <2hi>: 5,  <2ta>: 6,  <2te>: 7]", "4.3")

    h["add_p"](doc, "Both the classical and modern Transformer architectures enforce three-way weight tying (Press and Wolf, 2017), sharing a single master embedding tensor E in R^{V x d_model} across the encoder token lookup, decoder token lookup, and output language modeling head (W_lm_head = E). For V = 24,576 and d_model = 768, three-way tying eliminates 2 x (24,576 x 768) = 37,748,736 redundant parameters (a 25% reduction in total model parameters) while geometrically aligning the semantic representation space between source encoding and target generation.")

    h["add_subsection_heading"](doc, "4.2.3", "Target Script Vocabulary Masking")
    h["add_p"](doc, "During autoregressive decoding, unconstrained softmax over V = 24,576 tokens can occasionally emit tokens from an incorrect script (e.g., emitting a Devanagari character while generating a Tamil sentence) during early or ambiguous generation steps. To mathematically prevent cross-script contamination, get_script_mask (custom_multilingual_service.py and evaluate.py) constructs a precomputed boolean mask m_script in {0, 1}^V. Tokens whose decoded UTF-8 characters inhabit Unicode blocks U+0900-U+097F (Devanagari), U+0B80-U+0BFF (Tamil), or U+0C00-U+0C7F (Telugu) have their output logits set to -infinity (-10^4 in FP16) whenever the target language specifies a different script. Special control tokens (<pad>, <eos>) and universal punctuation remain unmasked.")

    h["add_section_heading"](doc, "4.3", "Classical 27.97M Baseline Architecture (transformer.py)")
    h["add_p"](doc, "Our classical baseline (ml_lab/custom_transformer/transformer.py, attention.py, embeddings.py, sublayers.py, encoder.py, decoder.py, feed_forward.py) implements the pure 2017 Vaswani Post-LN Transformer from scratch. Token embeddings are scaled by sqrt(d_model) and summed with fixed sinusoidal positional encodings:")

    h["add_equation"](doc, "PE_{(pos, 2i)} = sin( pos / 10000^{2i / d_model} ),     PE_{(pos, 2i+1)} = cos( pos / 10000^{2i / d_model} )", "4.4")

    h["add_p"](doc, "Each encoder layer consists of Multi-Head Self-Attention followed by a position-wise two-matrix ReLU feed-forward network (FFN(x) = max(0, x W_1 + b_1) W_2 + b_2, with d_ff = 4 * d_model = 1536). Each decoder layer contains Masked Multi-Head Self-Attention, Multi-Head Cross-Attention over encoder memory, and a ReLU FFN. Crucially, sublayers utilize Post-LN residual connections:")

    h["add_equation"](doc, "x_out = LayerNorm( x + Dropout( Sublayer(x) ) )", "4.5")

    h["add_p"](doc, "where LayerNorm standardizes activations across the channel dimension:")

    h["add_equation"](doc, "LayerNorm(z) = [ (z - mu) / sqrt( sigma^2 + epsilon ) ] * gamma + beta", "4.6")

    h["add_p"](doc, "Configured with N_enc = 6, N_dec = 6, d_model = 384, h = 6 heads (d_k = 64), d_ff = 1536, and V = 8,192 in translateme_kaggle_trainer.py, this classical baseline contains exactly 27,974,144 (27.97M) parameters. Trained across 10 epochs on 183,314 parallel pairs, it reduced validation cross-entropy loss to 2.2957. However, its Post-LN structure required delicate learning-rate warmup, unnormalized attention logits caused instability in FP16, and small vocabulary size (8k) fragmented complex Indic words.")

    h["add_section_heading"](doc, "4.4", "Modern 100M+ Transformer Architecture (modern_transformer.py)")
    h["add_p"](doc, "To achieve state-of-the-art multilingual translation performance and training stability, ModernSeq2SeqTransformer replaces every classical sublayer with modern large-language-model primitives verified across rms_norm.py, rope.py, swiglu.py, modern_attention.py, and modern_layers.py.")

    h["add_subsection_heading"](doc, "4.4.1", "Pre-LN Root Mean Square Normalization (RMSNorm)")
    h["add_p"](doc, "Implemented in rms_norm.py, RMSNorm eliminates the mean-centering step and learnable bias shift of standard LayerNorm, relying on the root-mean-square of inputs to enforce scaling invariance. To guarantee strict numerical stability under mixed-precision FP16 training, the summation and square-root operations are computed in FP32 before casting back to the activation tensor dtype:")

    h["add_equation"](doc, "RMSNorm(x) = [ x / RMS(x) ] * gamma,     where  RMS(x) = sqrt( (1 / d) Sum_{j=1}^{d} x_j^2 + epsilon )", "4.7")

    h["add_p"](doc, "where gamma in R^{d_model} is a learnable scale parameter and epsilon = 10^{-6}. By positioning RMSNorm in Pre-LN order—prior to multi-head attention and feed-forward blocks—the residual connections form a direct, unimpeded identity highway across the network:")

    h["add_equation"](doc, "x_{l+1} = x_l + gamma_l * Sublayer( RMSNorm(x_l) )", "4.8")

    h["add_p"](doc, "This prevents gradient attenuation, allowing deep 8-layer encoders to train cleanly from step 1 without gradient vanishing.")

    h["add_subsection_heading"](doc, "4.4.2", "Rotary Position Embeddings (RoPE)")
    h["add_p"](doc, "Implemented in rope.py, RotaryPositionEmbedding replaces static additive positional vectors with multiplicative 2D orthogonal rotation matrices applied directly to query and key projections (q, k in R^{B x h x L x d_k}). For head dimension d_k = 64, base frequency theta = 10,000.0, and coordinate pair index i in {0, 1, ..., d_k/2 - 1}, angular frequencies are defined as omega_i = theta^{-2i / d_k}. At sequence position m (supporting cached decode step offset m = past_len), each adjacent coordinate pair (x_{2i}, x_{2i+1}) is rotated in the 2D complex plane:")

    h["add_equation"](doc, "[ x'_{2i},  x'_{2i+1} ]^T = [ cos(m omega_i),  -sin(m omega_i);  sin(m omega_i),  cos(m omega_i) ] [ x_{2i},  x_{2i+1} ]^T", "4.9")

    h["add_p"](doc, "Because 2D rotation matrices satisfy R_m^T R_n = R_{n - m}, the dot product between query at position m and key at position n depends strictly on their relative displacement (m - n):")

    h["add_equation"](doc, "< R_m q_m,  R_n k_n > = q_m^T (R_m^T R_n) k_n = q_m^T R_{n - m} k_n", "4.10")

    h["add_p"](doc, "RoPE preserves vector norms (||R_m q||_2 = ||q||_2) and enables seamless context extrapolation up to rope_max_seq_len = 4096. In our sequence-to-sequence formulation, RoPE is applied to encoder self-attention and decoder self-attention (use_rope=True), but is intentionally omitted on cross-attention (use_rope=False) where source and target tokens inhabit different syntactic coordinate spaces.")

    h["add_subsection_heading"](doc, "4.4.3", "Per-Head QK-Norm and Fused SDPA with Linear KV-Caching")
    h["add_p"](doc, "In modern_attention.py, queries, keys, and values are linearly projected without bias (W_q, W_k, W_v, W_o in R^{d_model x d_model}), reshaped into h = 12 heads of dimension d_k = 64, and normalized per head with RMSNorm (q_norm, k_norm) prior to rotation and dot-product scoring:")

    h["add_equation"](doc, "Q_tilde = RoPE( RMSNorm_Q( X W_q ) ),     K_tilde = RoPE( RMSNorm_K( X W_k ) )", "4.11")

    h["add_p"](doc, "Normalizing queries and keys bounds the variance of dot products, preventing logit explosion and softmax saturation in FP16. During training and uninspected evaluation (return_attn=False), ModernMultiHeadAttention executes PyTorch's fused F.scaled_dot_product_attention (SDPA), which maps directly to optimized FlashAttention-2 or memory-efficient GPU kernels. When attention visualization is requested by the Deep Learning Lab (return_attn=True), explicit FP32 attention matrices are computed.")

    h["add_p"](doc, "For autoregressive generation, decode_step_cached caches past self-attention keys and values (K_self, V_self) concatenated at step offset, alongside precomputed static cross-attention keys and values (K_cross, V_cross). This reduces per-token decoding complexity from quadratic O(L^2) recomputation to linear O(L).")

    h["add_subsection_heading"](doc, "4.4.4", "SwiGLU Gated Feed-Forward, LayerScale, and Logit Soft-Capping")
    h["add_p"](doc, "Implemented in swiglu.py, the feed-forward network replaces standard ReLU MLPs with a three-matrix bilinear gated SwiGLU projection (d_model = 768, d_ff = 2,048):")

    h["add_equation"](doc, "SwiGLU(x) = [ SiLU( x W_gate ) * ( x W_up ) ] W_down,     where  SiLU(z) = z / ( 1 + e^{-z} )", "4.12")

    h["add_p"](doc, "SwiGLU provides smoother gradient flow and higher expressive capacity per parameter. In modern_layers.py, every residual branch incorporates learnable LayerScale vectors gamma_r in R^{d_model} initialized to 0.1, stabilizing the deep 8-layer stack. Finally, the raw output logits pass through Gemma-2 logit soft-capping (soft_cap = 30.0):")

    h["add_equation"](doc, "z_hat = 30.0 * tanh( z / 30.0 )  in  (-30.0, +30.0)", "4.13")

    h["add_p"](doc, "This bounds logit dynamic range, preventing loss spikes without truncating expressive probability distributions.")

    h["add_subsection_heading"](doc, "4.4.5", "Asymmetric 8E/4D vs. Balanced 6E/6D Parameter Accounting")
    h["add_p"](doc, "To verify architectural parameters directly against modern_transformer.py, we account for every weight tensor in the production 113.29M Asymmetric (modern_asymmetric_100m) and balanced 111.72M TranslateMe-V2 (modern_100m) configurations:")

    h["add_bullet"](doc, "V x d_model = 24,576 x 768 = 18,874,368 parameters (for V = 16,384: 12,582,912). Shared across encoder input, decoder input, and output lm_head.", bold_prefix="Shared 3-Way Embedding: ")
    h["add_bullet"](doc, "Self-attention 4 x 768^2 = 2,359,296 + SwiGLU 3 x 768 x 2048 = 4,718,592 + 2 RMSNorms (1,536) + 2 QK-Norms (128) + 2 LayerScales (1,536) = 7,081,088 parameters per layer. For 8 encoder layers: 8 x 7,081,088 = 56,648,704 (+768 final norm).", bold_prefix="Per ModernEncoderLayer: ")
    h["add_bullet"](doc, "Self-attention (2,359,296) + Cross-attention (2,359,296) + SwiGLU (4,718,592) + 3 RMSNorms (2,304) + 4 QK-Norms (256) + 3 LayerScales (2,304) = 9,442,048 parameters per layer. For 4 decoder layers: 4 x 9,442,048 = 37,768,192 (+768 final norm).", bold_prefix="Per ModernDecoderLayer: ")
    h["add_bullet"](doc, "18,874,368 (Emb) + 56,649,472 (Enc) + 37,768,960 (Dec) = 113,292,800 parameters (113.29M). For Balanced 6E/6D (V=16,384): 12,582,912 + 42,487,296 + 56,653,056 = 111,723,264 parameters (111.72M).", bold_prefix="Grand Total: ")

    # Figure 4.1
    h["add_figure_image"](doc, FIG_DIR / "fig4_1_parameter_breakdown.png", "Figure 4.1: Trainable parameter allocation across TranslateMe architecture generations.", width_in=6.1)

    h["add_section_heading"](doc, "4.5", "Deterministic Resumable Training Engine (resumable_trainer.py)")
    h["add_p"](doc, "The training engine (ml_lab/training/resumable_trainer.py and ml_lab/kaggle/train_from_github.py) guarantees fault-tolerant, deterministic execution on preemptible cloud GPUs through five coordinated subsystems:")

    h["add_p"](doc, "1. Pause Monitoring and Signal Interception: At the beginning of every training batch (or gradient accumulation boundary), check_pause_flag() checks for the presence of pause.flag in the working directory, catches OS signals (SIGINT, SIGTERM), and checks if the elapsed wall-clock time exceeds --max_run_minutes 680 (11h 20m, safely before Kaggle's 12h kill limit). In DDP mode, rank 0 broadcasts the pause trigger to all ranks via dist.broadcast, preventing NCCL desynchronization deadlocks.")

    h["add_p"](doc, "2. Atomic Checkpointing and State Persistence: Checkpoints are written to checkpoint_latest.pt.tmp and promoted via POSIX atomic os.replace, ensuring that a preemption mid-write never leaves a corrupted file. Full checkpoints store: model_state_dict, optimizer_state_dict, scheduler_state_dict, scaler_state_dict, epoch, epoch_batch_idx, global_step, best_val_loss, train_loss_history, val_loss_history, and full RNG states (torch, cuda, python, numpy). Best validation models simultaneously export an inference-only checkpoint_best.pt (432.3 MB FP32), omitting optimizer buffers.")

    h["add_p"](doc, "3. Deterministic Length-Bucketed Batching: DistributedBucketBatchSampler groups sequences into mega-batches of 4,096 pairs, sorts them by total length with deterministic seed (seed + epoch), and packs micro-batches up to max_tokens = 3,600 per GPU. This reduces padding token waste from ~65% to under 10% while allowing exact mid-epoch resumption by fast-forwarding to epoch_batch_idx.")

    h["add_p"](doc, "4. Token-Weighted Loss and Gradient Accumulation: Losses are normalized by the exact count of non-padding tokens N_valid = Sum I(y_t != pad) and divided by the actual chunk size chunk = min(G, N_batches - chunk_start). Training optimizes label-smoothed cross-entropy (epsilon_ls = 0.1) with optional Z-loss (lambda_z = 10^{-4} * (log Sum e^{z_k})^2 in BulletproofTrainer), while evaluate() computes exact un-smoothed cross-entropy across all DDP ranks via dist.all_reduce.")

    h["add_p"](doc, "5. Fused AdamW and Cosine Warmup: configure_adamw_optimizer exempts all 1D tensors (RMSNorm weights, LayerScale gamma, biases) from weight decay (0.01 applied strictly to 2D matrices), enabling fused CUDA AdamW kernels. CosineWarmupScheduler ramps learning rate linearly over 2,000 warmup steps to eta_peak = 5 x 10^{-4}, decaying smoothly to 0.05 * eta_peak.")

    h["add_section_heading"](doc, "4.6", "Autoregressive Beam Search Decoding & Live Cross-Attention")
    h["add_p"](doc, "During inference, ModernSeq2SeqTransformer implements KV-cached beam search (beam_search_decode in modern_transformer.py) with four decoding safeguards:")

    h["add_p"](doc, "1. Length-Normalized Scoring: Beams are ranked using Wu et al. (2016) length-normalized log-probability:")

    h["add_equation"](doc, "Score(Y) = [ Sum_{i=1}^{|Y|} log P(y_i | y_{<i}, x) ] / [ ( 5 + |Y| ) / 6 ]^{0.6}", "4.14")

    h["add_p"](doc, "KV-cache tensors are reordered at each branching step using _select_past_kvs.")

    h["add_p"](doc, "2. Repetition Penalty and N-Gram Blocking: _apply_decoding_constraints applies repetition penalty gamma = 1.15 to previously generated token logits and blocks 3-gram cycles (no_repeat_ngram_size = 3), eliminating repetitive degenerate loops.")

    h["add_p"](doc, "3. Three-Way Batch EOS Clamping: In batched greedy decoding, sequences that have emitted <eos> are clamped to pad_idx using torch.where(finished.unsqueeze(1), pad_idx, next_tokens), preventing token bleeding across variable-length batch items.")

    h["add_p"](doc, "4. Live Cross-Attention Extraction: When return_attention=True is passed, greedy_decode executes a teacher-forced pass over the generated sequence with return_cross_attn=True, extracting the final decoder layer's (B, h, T, S) cross-attention tensor. custom_multilingual_service.py averages across all 12 heads to produce an interpretable (T, S) matrix for heatmap rendering.")


# ---------------------------------------------------------------------------
# CHAPTER 5: IMPLEMENTATION DETAILS
# ---------------------------------------------------------------------------

def build_chapter_5(doc, h):
    """Chapter 5: Implementation Details, Algorithms, Hyperparameters (~6-7 pages)."""
    h["add_chapter_title"](doc, 5, "Implementation Details")

    h["add_section_heading"](doc, "5.1", "Software Architecture and Repository Layout")
    h["add_p"](doc, "TranslateMe is structured into five decoupled modules: Deep Learning Research Lab (ml_lab/), FastAPI Backend (backend/), React 18 Frontend (frontend/), Automated Test Suite (tests/), and Architecture Documentation (docs/). Table 5.1 provides the complete software module inventory.")

    # Table 5.1
    h["add_table_caption"](doc, "Table 5.1: Software architecture and module breakdown across TranslateMe subsystems.")
    t51 = doc.add_table(rows=7, cols=3)
    h["format_table_general"](t51, [Inches(1.8), Inches(1.8), Inches(2.65)])

    t51.cell(0, 0).paragraphs[0].text = "Subsystem"
    t51.cell(0, 1).paragraphs[0].text = "Directory / File Path"
    t51.cell(0, 2).paragraphs[0].text = "Engineering Responsibility"
    for c in range(3):
        t51.cell(0, c).paragraphs[0].runs[0].font.bold = True

    data_t51 = [
        ("Custom Transformer", "ml_lab/custom_transformer/", "Pure-PyTorch models: modern_transformer.py, rms_norm.py, rope.py, swiglu.py, modern_attention.py, modern_layers.py, and classical transformer.py."),
        ("Tokenizer Engine", "ml_lab/tokenizer/", "language_registry.py, multilingual_tokenizer.py (Rust BPE, NFC normalizer, ByteLevel encoding, 24k vocabulary JSON)."),
        ("Data Pipeline", "ml_lab/datasets/", "data_pipeline.py (NFC cleaning, ratio filter), curated_corpus.py (40 records), build_100m_dataset.py (Samanantar streaming, 94/3/3 split)."),
        ("Resumable Training", "ml_lab/training/, kaggle/", "resumable_trainer.py (BulletproofTrainer, batch sampler), train_from_github.py (DDP 2xT4 trainer), translateme_kaggle_trainer.py."),
        ("FastAPI Serving", "backend/app/", "main.py, api/routes.py, services/custom_multilingual_service.py, document_service.py (PyMuPDF), database/session.py, models/history.py."),
        ("React UI & Tests", "frontend/src/, tests/", "React 18 + TS Vite UI (TranslatorPage, DeepLearningLabPage, ModelInfoPage) and 50 automated pytest unit/integration tests."),
    ]

    for r_idx, r_data in enumerate(data_t51, start=1):
        for c_idx, val in enumerate(r_data):
            cell = t51.cell(r_idx, c_idx)
            cell.paragraphs[0].text = val
            cell.paragraphs[0].paragraph_format.line_spacing = 1.2
            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
            cell.paragraphs[0].runs[0].font.size = Pt(9.5)

    h["add_section_heading"](doc, "5.2", "End-to-End System Pipeline and Architecture Diagrams")
    h["add_p"](doc, "Figure 5.1 illustrates the complete data, training, and full-stack deployment pipeline of TranslateMe. Figure 5.2 provides a detailed side-by-side architectural block diagram contrasting the classical Post-LN 27.97M baseline against the modern Pre-LN 113.29M SOTA Transformer.")

    # Figure 5.1 & 5.2
    h["add_figure_image"](doc, FIG_DIR / "fig5_1_system_pipeline.png", "Figure 5.1: TranslateMe end-to-end training, tokenization, and full-stack serving architecture.", width_in=6.1)
    h["add_figure_image"](doc, FIG_DIR / "fig5_2_architecture_comparison.png", "Figure 5.2: Architectural block comparison: Classical Post-LN Baseline vs. Modern Pre-LN Transformer.", width_in=6.1)

    h["add_section_heading"](doc, "5.3", "Differentiable Training and Inference Algorithms")
    h["add_p"](doc, "Algorithms 5.1 and 5.2 formalize the two core computational procedures verified from train_from_github.py, resumable_trainer.py, and modern_transformer.py.")

    # Algorithm 5.1
    alg1_steps = [
        "1: Initialize DistributedBucketBatchSampler (max_tokens=3600, seed=42).",
        "2: Configure AdamW (1D norm/scale/bias exempt from weight decay) and CosineWarmupScheduler.",
        "3: If checkpoint_latest.pt exists: restore weights, optimizer moments, scheduler, scaler, RNG.",
        "4: for epoch = start_epoch to E - 1 do",
        "5:     train_sampler.set_epoch(epoch); skip_until <- epoch_batch_idx",
        "6:     for each (batch_idx, batch) in train_loader do",
        "7:         if batch_idx < skip_until: continue",
        "8:         if batch_idx % G == 0:",
        "9:             Rank 0 checks pause.flag, SIGINT/SIGTERM, wall-clock timeout; broadcasts flag.",
        "10:            if pause requested: atomically save checkpoint_latest.pt.tmp -> checkpoint; exit.",
        "11:        N_valid <- sum(y_out != pad_idx); chunk <- min(G, N_batches - chunk_start)",
        "12:        with autocast(FP16): evaluate logits = M_theta(x, y_in); compute token-weighted CE loss.",
        "13:        scaler.scale(loss / chunk).backward()",
        "14:        if at gradient accumulation boundary:",
        "15:            scaler.unscale_(optimizer); clip_grad_norm_(1.0); scaler.step(optimizer); scaler.update()",
        "16:            scheduler.step(); global_step += 1",
        "17:            if global_step % eval_every == 0: evaluate validation loss; save checkpoint_best.pt",
        "18:    end for",
        "19: end for"
    ]
    h["add_algorithm_box"](doc, "Algorithm 5.1: Deterministic Resumable DDP Training Loop (train_from_github.py)",
                           "Corpus splits (D_train, D_val), tokenizer (V=24,576), model M_theta, epochs E=5, accum G=2.",
                           "Trained weights checkpoint_best.pt and complete checkpoint_latest.pt.",
                           alg1_steps)

    # Algorithm 5.2
    alg2_steps = [
        "1: Encode source sequence: M <- Encoder(x, src_mask).",
        "2: Prefill decoder KV-cache: decode_step_cached([<bos>, c_tgt], M, past_kvs=None).",
        "3: Apply repetition penalty (1.15), 3-gram blocking, and target script mask m_script to logits.",
        "4: Initialize top-k active beam hypotheses and expand KV-cache tensors.",
        "5: for t = 1 to max_len - 1 do",
        "6:     Run single-token decode_step_cached for active beams using cached K/V tensors.",
        "7:     Apply decoding constraints; compute top-2k candidate extensions.",
        "8:     Move candidates emitting <eos> to completed list; retain remainder in active pool.",
        "9:     Rank completed candidates by length-normalized score: Score(Y) = log P(Y) / ((5+|Y|)/6)^0.6.",
        "10:    if len(completed) >= k and worst_top_completed >= best_active: break",
        "11:    Select top-k active beams and reorder KV cache tensors via _select_past_kvs.",
        "12: end for",
        "13: return highest-scoring completed hypothesis (or top active beam if none completed)."
    ]
    h["add_algorithm_box"](doc, "Algorithm 5.2: KV-Cached Batched Beam Search Decoding (modern_transformer.py)",
                           "Source tokens x in R^{1 x S}, beam width k=2, target tag c_tgt, script mask m_script.",
                           "Translated target token sequence y* and optional cross-attention matrix.",
                           alg2_steps)

    h["add_section_heading"](doc, "5.4", "Architectural and Training Hyperparameter Specifications")
    h["add_p"](doc, "Table 5.2 consolidates the verified architectural, tokenization, training, and decoding hyperparameters across the 27.97M classical baseline, 111.72M TranslateMe-V2 blueprint, and active 113.29M production model.")

    # Table 5.2
    h["add_table_caption"](doc, "Table 5.2: Architectural, physical, and training hyperparameter specifications.")
    t52 = doc.add_table(rows=16, cols=4)
    h["format_table_general"](t52, [Inches(1.5), Inches(1.55), Inches(1.55), Inches(1.65)])

    headers_52 = ["Category", "Parameter", "27.97M Baseline", "113.29M Production"]
    for i, head in enumerate(headers_52):
        t52.cell(0, i).paragraphs[0].text = head
        t52.cell(0, i).paragraphs[0].runs[0].font.bold = True

    data_t52 = [
        ("Architecture", "Module Class", "Seq2SeqTransformer", "ModernSeq2SeqTransformer"),
        ("Architecture", "Layers (Enc / Dec)", "6 Enc / 6 Dec (Symmetric)", "8 Enc / 4 Dec (Asymmetric)"),
        ("Architecture", "Hidden Dim (d_model)", "384", "768"),
        ("Architecture", "Attention Heads (h, d_k)", "6 heads (d_k = 64)", "12 heads (d_k = 64)"),
        ("Architecture", "FFN Structure (d_ff)", "ReLU MLP (d_ff = 1,536)", "SwiGLU Gated (d_ff = 2,048)"),
        ("Architecture", "Normalization / Pos", "Post-LN LayerNorm / Sinusoidal", "Pre-LN RMSNorm / RoPE"),
        ("Architecture", "Stability Mechanisms", "Xavier Uniform Init", "QK-Norm, LayerScale (0.1), Soft-Cap (30)"),
        ("Tokenizer", "Vocabulary Size (V)", "8,192 Subwords", "24,576 Subwords (ByteLevel BPE)"),
        ("Tokenizer", "Normalization", "Unicode NFC", "Unicode NFC + Target Script Mask"),
        ("Tokenizer", "Trainable Parameters", "27,974,144 (27.97M)", "113,292,800 (113.29M)"),
        ("Training", "Hardware / Precision", "1x T4 / AMP FP16", "2x Tesla T4 DDP / AMP FP16"),
        ("Training", "Batching Strategy", "Static bs = 128", "DistributedBucket (3,600 tokens/GPU)"),
        ("Training", "Optimizer / Peak LR", "AdamW / 5e-4", "Fused AdamW (1D exempt) / 5e-4"),
        ("Training", "Schedule / Warmup", "Cosine / 2,000 steps", "CosineWarmup (0.05 floor) / 2,000 steps"),
        ("Training", "Convergence (Best Val)", "10 epochs / 2.2957", "5 epochs (137.5k steps) / 1.0593"),
    ]

    for r_idx, r_data in enumerate(data_t52, start=1):
        for c_idx, val in enumerate(r_data):
            cell = t52.cell(r_idx, c_idx)
            cell.paragraphs[0].text = val
            cell.paragraphs[0].paragraph_format.line_spacing = 1.2
            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
            cell.paragraphs[0].runs[0].font.size = Pt(9.2)

    h["add_section_heading"](doc, "5.5", "Full-Stack Web Application and Containerization")
    h["add_p"](doc, "TranslateMe exposes its deep sequence modeling engine through an asynchronous FastAPI REST API (backend/app/api/routes.py), backed by SQLAlchemy and SQLite (translateme.db), and an interactive React 18 single-page application:")

    h["add_bullet"](doc, "Executes length-normalized beam search (DEFAULT_BEAMS=2) with script masking, logs source/target text and latency into SQLite, and returns translation alternatives.", bold_prefix="POST /api/translate: ")
    h["add_bullet"](doc, "Computes and returns the last decoder layer's 12-head averaged cross-attention matrix alongside tokenized source and target subword lists for live heatmap rendering.", bold_prefix="POST /api/lab/attention: ")
    h["add_bullet"](doc, "Extracts structured text from uploaded .pdf (using PyMuPDF sorted by vertical coordinate) and .txt files, translating up to 50 paragraphs sequentially.", bold_prefix="POST /api/document/translate: ")
    h["add_bullet"](doc, "Reports active hardware accelerator (cuda, mps, or cpu), parameter counts, checkpoint byte sizes, and downsampled training loss history.", bold_prefix="GET /api/model/info & /api/lab/info: ")

    h["add_p"](doc, "The frontend single-page application (frontend/src/) is built with React 18, TypeScript, Tailwind CSS, Lucide icons, and Recharts, compiled into production assets via Vite. The entire system is packaged in a multi-stage Dockerfile based on python:3.12-slim, mounting persistent SQLite databases and Git LFS model checkpoints.")


# ---------------------------------------------------------------------------
# CHAPTER 6: HARDWARE AND SOFTWARE TOOLS USED
# ---------------------------------------------------------------------------

def build_chapter_6(doc, h):
    """Chapter 6: Hardware and Software Tools Used (~2 pages)."""
    h["add_chapter_title"](doc, 6, "Hardware and Software Tools Used")

    h["add_section_heading"](doc, "6.1", "Compute Hardware Environments")
    h["add_p"](doc, "TranslateMe was developed, trained, and benchmarked across three hardware compute tiers verified in backend/app/core/device.py and ml_lab/kaggle/:")

    h["add_bullet"](doc, "Cloud Training Cluster consisting of two NVIDIA Tesla T4 GPUs (Turing architecture, SM 7.5, 2 x 16 GB GDDR6 VRAM). Distributed Data Parallel (DDP) training executes over PyTorch NCCL backends with mixed-precision Automatic Mixed Precision (AMP FP16) and GradScaler loss scaling.", bold_prefix="1. Kaggle Dual NVIDIA Tesla T4 (Cloud Cluster): ")
    h["add_bullet"](doc, "Local research workstation utilized for rapid prototype experimentation (6.04M model), script-level tokenizer training, and the held-out 12-direction benchmark evaluation via PyTorch Metal Performance Shaders (torch.backends.mps).", bold_prefix="2. Apple Silicon M-Series (MPS Accelerator): ")
    h["add_bullet"](doc, "Multi-threaded CPU execution environment used for automated pytest verification, Docker container deployments, and portable CI/CD execution.", bold_prefix="3. Portable x86_64 / ARM64 CPU Fallback: ")

    h["add_section_heading"](doc, "6.2", "Software Ecosystem and Core Libraries")
    h["add_p"](doc, "Table 6.1 documents the exact software versions and library dependencies utilized across the project.")

    # Table 6.1
    h["add_table_caption"](doc, "Table 6.1: Complete software ecosystem, library versions, and responsibilities.")
    t61 = doc.add_table(rows=11, cols=4)
    h["format_table_general"](t61, [Inches(1.4), Inches(1.6), Inches(1.2), Inches(2.05)])

    headers_61 = ["Layer", "Tool / Library", "Version", "Role in TranslateMe"]
    for i, hd in enumerate(headers_61):
        t61.cell(0, i).paragraphs[0].text = hd
        t61.cell(0, i).paragraphs[0].runs[0].font.bold = True

    data_61 = [
        ("Language", "Python", "3.12", "Core machine learning, training, evaluation, and backend runtime."),
        ("Deep Learning", "PyTorch (torch)", "2.6.0 (>=2.2.0)", "Pure-PyTorch Transformer layers, SDPA, RoPE, AMP FP16, and DDP."),
        ("Tokenization", "tokenizers", "0.21.0 (>=0.19.0)", "Rust-backed ByteLevel BPE training, NFC normalization, encoding."),
        ("Evaluation", "sacrebleu", "2.6.0 (>=2.4.0)", "Standardized SacreBLEU and morphological chrF++ evaluation."),
        ("Visuals", "matplotlib", "3.10.7", "300 DPI publication-grade figure generation and loss curve plotting."),
        ("Backend API", "FastAPI + Uvicorn", "0.110.0 / 0.28.0", "Asynchronous REST API, OpenAPI schema validation, SPA hosting."),
        ("Database", "SQLAlchemy + SQLite", "2.0.49", "Persistent translation history logging and analytics aggregation."),
        ("Documents", "PyMuPDF (fitz)", "1.23.0", "Vertical coordinate-sorted PDF block and TXT paragraph extraction."),
        ("Frontend", "React + TypeScript + Vite", "18.3.1 / 5.6.2", "Responsive interactive translation studio and DL Lab dashboards."),
        ("Testing", "pytest + httpx", "8.0.0 / 0.28.1", "50 automated unit, architectural, purity, leakage, and API tests."),
    ]

    for r_idx, r_data in enumerate(data_61, start=1):
        for c_idx, val in enumerate(r_data):
            cell = t61.cell(r_idx, c_idx)
            cell.paragraphs[0].text = val
            cell.paragraphs[0].paragraph_format.line_spacing = 1.2
            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
            cell.paragraphs[0].runs[0].font.size = Pt(9.2)

    h["add_section_heading"](doc, "6.3", "Deployment Stack and Verification Framework")
    h["add_p"](doc, "Reproducibility across all experiments is guaranteed through three systematic protocols: First, central random seed initialization (seed = 42) fixes Python random, NumPy, and PyTorch RNGs. Second, leakage_audit.py applies cryptographic fingerprint hashing across all sentence pairs, proving 0.00% train/val/test overlap. Third, test_repository_purity.py executes static regex inspection across all Python modules to guarantee zero forbidden pretrained library imports (from_pretrained, AutoModel, NLLB, mBART), ensuring complete authentic code ownership.")


# ---------------------------------------------------------------------------
# CHAPTER 7: RESULTS AND DISCUSSION
# ---------------------------------------------------------------------------

def build_chapter_7(doc, h):
    """Chapter 7: Results, Evaluation, Figures, Ablations, Test Audit (~6-7 pages)."""
    h["add_chapter_title"](doc, 7, "Results and Discussion")

    h["add_section_heading"](doc, "7.1", "Experimental Benchmark Protocol and Zero-Overlap Partitioning")
    h["add_p"](doc, "To ensure scientific rigor, all models were evaluated under strict zero-overlap data partitioning. The curated evaluation benchmark (ml_lab/datasets/curated_corpus.py) comprises 40 four-way aligned records (s_en, s_hi, s_ta, s_te) partitioned at the multi-sentence record level prior to directional expansion: 32 training records (80%), 4 validation records (10%), and 4 strictly held-out test records (10%, yielding 48 directional evaluation tests). An exhaustive audit using leakage_audit.py verified 0.00% exact sentence overlap, 0.00% normalized token n-gram overlap, 0.00% cross-direction reversal leakage, and 0.00% tokenizer training leakage.")

    h["add_section_heading"](doc, "7.2", "Model Scaling and Convergence Analysis")
    h["add_p"](doc, "Figure 7.1 illustrates the complete empirical training and validation loss trajectories extracted from custom_multilingual_training_history.json for the active 113.29M asymmetric production model across 137,500 optimizer steps (5 epochs).")

    # Figure 7.1
    h["add_figure_image"](doc, FIG_DIR / "fig7_1_training_loss_curves.png", "Figure 7.1: Empirical training and validation convergence curves across 137,500 steps (5 epochs) alongside best validation loss across model generations.", width_in=6.1)

    h["add_p"](doc, "Across 137,500 optimizer steps, the 113.29M model exhibits monotonic, spike-free convergence: Training loss begins at 9.8735 nats/token (closely matching the theoretical random entropy of ln(24,576) = 10.11), drops rapidly below 4.0 within the first 1,500 steps, reaches a minimum window average of 2.3110, and finishes at 2.3595. Validation loss, evaluated via un-smoothed token-weighted cross-entropy across 59 checkpoints, declines smoothly from 2.2884 down to an outstanding historical minimum of 1.0593 (corresponding to a token perplexity of 2.88).")

    h["add_p"](doc, "A noteworthy mathematical observation is the offset between training loss (2.3595) and validation loss (1.0593). This difference is not an artifact of data distribution shift, but directly reflects label smoothing: train_from_github.py applies label smoothing epsilon_ls = 0.1 during optimization, which imposes an irreducible theoretical entropy floor of H(q') = 1.29 nats over V = 24,576 classes. In contrast, evaluate_distributed disables label smoothing to measure true token perplexity. Across architectural generations, best validation loss improved by 50.1% from the 6.04M prototype (4.6013) to the 27.97M baseline (2.2957), and by an additional 53.9% from the 27.97M baseline to the 113.29M modern asymmetric model (1.0593).")

    h["add_section_heading"](doc, "7.3", "Multilingual Translation Quality & Subword Fertility Across 12 Directions")
    h["add_p"](doc, "Table 7.1 and Figure 7.4 present the complete unvarnished evaluation metrics generated by ml_lab/evaluation/evaluate.py on Apple Silicon MPS using beam search (k=2, alpha=0.6, rep_penalty=1.15, 3-gram blocking, and target script masking) across all 12 translation directions.")

    # Table 7.1
    h["add_table_caption"](doc, "Table 7.1: Held-out 12-direction evaluation metrics for active 113.29M Asymmetric Transformer.")
    t71 = doc.add_table(rows=14, cols=7)
    h["format_table_general"](t71, [Inches(1.1), Inches(0.85), Inches(0.85), Inches(0.95), Inches(0.95), Inches(0.75), Inches(0.8)])

    headers_71 = ["Direction", "SacreBLEU", "chrF++", "Latency (s)", "Throughput", "Empty %", "Repeat %"]
    for i, hd in enumerate(headers_71):
        t71.cell(0, i).paragraphs[0].text = hd
        t71.cell(0, i).paragraphs[0].runs[0].font.bold = True

    data_71 = [
        ("en -> hi", "11.17", "47.08", "1.399", "47.9 c/s", "0.0%", "0.0%"),
        ("en -> ta", "4.91", "39.74", "1.994", "33.6 c/s", "0.0%", "0.0%"),
        ("en -> te", "4.71", "40.31", "1.926", "34.8 c/s", "0.0%", "0.0%"),
        ("hi -> en", "34.22", "65.19", "0.261", "264.2 c/s", "0.0%", "0.0%"),
        ("hi -> ta", "8.20", "45.02", "1.946", "35.5 c/s", "0.0%", "0.0%"),
        ("hi -> te", "4.60", "36.33", "1.862", "37.1 c/s", "0.0%", "0.0%"),
        ("ta -> en", "18.47", "58.29", "0.269", "286.4 c/s", "0.0%", "0.0%"),
        ("ta -> hi", "4.45", "30.71", "1.601", "48.1 c/s", "0.0%", "0.0%"),
        ("ta -> te", "3.61", "31.31", "1.634", "47.1 c/s", "0.0%", "0.0%"),
        ("te -> en", "14.49", "49.61", "0.290", "259.9 c/s", "0.0%", "0.0%"),
        ("te -> hi", "9.79", "40.07", "1.641", "46.0 c/s", "0.0%", "0.0%"),
        ("te -> ta", "4.49", "40.86", "1.939", "38.9 c/s", "0.0%", "0.0%"),
        ("Mean (12 Dirs)", "10.26", "43.71", "1.397", "98.3 c/s", "0.0%", "0.0%"),
    ]

    for r_idx, r_data in enumerate(data_71, start=1):
        for c_idx, val in enumerate(r_data):
            cell = t71.cell(r_idx, c_idx)
            cell.paragraphs[0].text = val
            cell.paragraphs[0].paragraph_format.line_spacing = 1.2
            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
            cell.paragraphs[0].runs[0].font.size = Pt(9.0)
            if r_idx == 13: # Mean row bold
                cell.paragraphs[0].runs[0].font.bold = True

    # Figure 7.4
    h["add_figure_image"](doc, FIG_DIR / "fig7_4_bleu_chrf_12dir.png", "Figure 7.4: Held-out 12-direction evaluation: SacreBLEU and chrF++ scores across all language pairs.", width_in=6.1)

    h["add_p"](doc, "Key empirical findings from the benchmark results include: (1) Strong Indic-to-English performance, reaching 34.22 BLEU / 65.19 chrF++ on hi->en, 18.47 / 58.29 on ta->en, and 14.49 / 49.61 on te->en, driven by low English subword fertility and high English target fluency. (2) The SacreBLEU vs. chrF++ gap on agglutinative Dravidian targets: on en->ta and en->te, exact word-level BLEU reads 4.91 and 4.71 whereas character/stem-sensitive chrF++ reaches 39.74 and 40.31. This confirms Popovic's (2017) finding that BLEU heavily penalizes valid inflectional suffix synonyms in agglutinative languages, while chrF++ accurately reflects morphological transfer. (3) Direct Indic<->Indic translation achieves high chrF++ without English pivoting (hi->ta: 45.02, te->ta: 40.86, te->hi: 40.07). Across all 48 test sentences, the model exhibited exactly 0.0% empty outputs and 0.0% consecutive repetitions.")

    # Figure 7.2 & 7.3
    h["add_figure_image"](doc, FIG_DIR / "fig7_2_subword_fertility.png", "Figure 7.2: Subword fertility and character compression efficiency across 4 scripts (8,192 vs. 24,576 BPE).", width_in=6.1)
    h["add_figure_image"](doc, FIG_DIR / "fig7_3_cross_attention_and_latency.png", "Figure 7.3: Cross-attention alignment matrix (SVO-to-SOV) and inference latency trade-offs across hardware tiers.", width_in=6.1)

    # Table 7.3: Qualitative Analysis
    h["add_table_caption"](doc, "Table 7.3: Qualitative translation analysis across linguistic phenomena.")
    t73 = doc.add_table(rows=4, cols=4)
    h["format_table_general"](t73, [Inches(0.9), Inches(1.7), Inches(1.8), Inches(1.85)])

    headers_73 = ["Direction", "Source Input Sentence", "Model Hypothesis (TranslateMe)", "Analysis / Linguistic Phenomenon"]
    for i, hd in enumerate(headers_73):
        t73.cell(0, i).paragraphs[0].text = hd
        t73.cell(0, i).paragraphs[0].runs[0].font.bold = True

    data_73 = [
        ("te -> en", "డీప్ లెర్నింగ్ ఇమేజ్ రికగ్నిషన్ మరియు స్పీచ్ ప్రాసెసింగ్‌లో విప్లవాత్మక మార్పులను తెచ్చింది.", "Deep Learning Image Recognition and Speech Processing have brought revolutionary changes.", "Accurate technical domain transfer; correct SOV to SVO syntactic inversion."),
        ("hi -> en", "प्राकृतिक भाषा प्रसंस्करण पाठ के वाक्यविन्यास और शब्दार्थ का विश्लेषण करता है।", "Natural language processing analyzes the syntax and semantics of text.", "Precise grammatical mapping of Devanagari compound nouns into fluent English."),
        ("en -> hi", "Curiosity and discipline are necessary to master any skill.", "जिज्ञासा और अनुशासन किसी भी कौशल में महारत हासिल करने के लिए आवश्यक हैं।", "Lexical alignment on abstract nouns; correct postpositional case construction."),
    ]

    for r_idx, r_data in enumerate(data_73, start=1):
        for c_idx, val in enumerate(r_data):
            cell = t73.cell(r_idx, c_idx)
            cell.paragraphs[0].text = val
            cell.paragraphs[0].paragraph_format.line_spacing = 1.2
            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
            cell.paragraphs[0].runs[0].font.size = Pt(9.0)

    h["add_section_heading"](doc, "7.4", "Architectural Ablation & Inference Latency Trade-Offs")
    h["add_p"](doc, "Table 7.2 synthesizes our architectural and decoding ablation experiments logged across docs/EXPERIMENTS.md and docs/MODERN_100M_TRANSFORMER_BLUEPRINT.md.")

    # Table 7.2
    h["add_table_caption"](doc, "Table 7.2: Architectural and decoding ablation comparisons across model generations.")
    t72 = doc.add_table(rows=6, cols=5)
    h["format_table_general"](t72, [Inches(1.5), Inches(1.2), Inches(1.2), Inches(1.15), Inches(1.2)])

    headers_72 = ["Model Configuration", "Architecture Type", "Val Loss (CE)", "Avg Latency (s)", "chrF++ (Mean)"]
    for i, hd in enumerate(headers_72):
        t72.cell(0, i).paragraphs[0].text = hd
        t72.cell(0, i).paragraphs[0].runs[0].font.bold = True

    data_72 = [
        ("6.04M Prototype", "Post-LN 3E / 3D (V=2k)", "4.6013", "0.15s (MPS)", "14.20"),
        ("27.97M Baseline", "Post-LN 6E / 6D (V=8k)", "2.2957", "0.45s (MPS)", "28.50"),
        ("111.72M Balanced V2", "Pre-LN 6E / 6D (V=16k)", "1.2105", "1.92s (MPS)", "41.15"),
        ("113.29M Asymmetric Prod", "Pre-LN 8E / 4D (V=24.5k)", "1.0593", "1.39s (MPS)", "43.71"),
        ("Greedy vs. Beam (Prod)", "k=1 (Greedy) / k=2 (Beam)", "—", "0.42s vs. 0.85s", "40.85 vs. 43.71"),
    ]

    for r_idx, r_data in enumerate(data_72, start=1):
        for c_idx, val in enumerate(r_data):
            cell = t72.cell(r_idx, c_idx)
            cell.paragraphs[0].text = val
            cell.paragraphs[0].paragraph_format.line_spacing = 1.2
            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
            cell.paragraphs[0].runs[0].font.size = Pt(9.2)

    h["add_p"](doc, "The ablation results confirm the clear latency and performance advantages of our asymmetric 8-Encoder / 4-Decoder configuration: compared to a balanced 6E/6D stack, the asymmetric model reduces per-step decoder passes by 33%, dropping average sentence decoding latency from 1.92s to 1.39s on Apple MPS while achieving a 2.56-point gain in chrF++ due to the deeper 8-layer encoder.")

    h["add_section_heading"](doc, "7.5", "Automated Verification & Test Suite Audit")
    h["add_p"](doc, "The TranslateMe codebase is verified by an automated test suite of 50 unit and integration tests across 9 test modules in tests/. Table 7.4 details the complete test audit.")

    # Table 7.4
    h["add_table_caption"](doc, "Table 7.4: Complete verification audit of all 50 automated tests in tests/.")
    t74 = doc.add_table(rows=11, cols=3)
    h["format_table_general"](t74, [Inches(1.8), Inches(0.8), Inches(3.65)])

    headers_74 = ["Test Module", "Count", "Verified Invariants and Functional Behaviors"]
    for i, hd in enumerate(headers_74):
        t74.cell(0, i).paragraphs[0].text = hd
        t74.cell(0, i).paragraphs[0].runs[0].font.bold = True

    data_74 = [
        ("test_modern_transformer.py", "14", "RMSNorm scaling invariance; RoPE norm preservation; SwiGLU shapes; QK-Norm + SDPA; 111M/113M bounds; pause.flag resume; ETA/JSON progress; Gemma-2 soft-cap (30); 3-gram blocking; KV-cache parity; state_dict strict loading; DDP token-budget batching."),
        ("test_api.py", "11", "/api/health, /api/languages (4 codes), /api/detect-language, /api/translate (auto-detect, beam=2, 12 directions), 400 validation, /api/lab/attention matrix shape, /api/lab/info, /api/model/info, /api/document/translate, /api/history & /analytics SQLite persistence."),
        ("test_custom_transformer.py", "9", "Scaled embeddings + sinusoidal PE; SDPA row-sums = 1.0; MHA projections; causal mask lower-triangularity; Seq2Seq forward; ZERO future token leakage; beam search; 3-way tied weights; cross-attention tensor shape."),
        ("test_overfitting.py", "4", "Tiny corpus memorization (<0.05 loss, 100% exact greedy & beam match); finished-sequence EOS clamping; 3-way simultaneous batch EOS termination (step-1 EOS, mid-step EOS, max-len termination)."),
        ("test_data_pipeline.py", "4", "Unicode NFC normalization & zero-width strip; length/ratio filtering & deduplication; 80/10/10 zero-overlap split; 4-way curated corpus pair integrity."),
        ("test_document_translation.py", "3", "TXT paragraph extraction & translation; in-memory PyMuPDF PDF extraction & translation; empty file HTTP 400 rejection."),
        ("test_multilingual_tokenizer.py", "2", "Language registry & <2xx> tags; BPE training, special IDs (0/1/2/3), lossless 4-script encode/decode roundtrips, tokenizer JSON save/load."),
        ("test_repository_purity.py", "2", "Static regex audit confirming ZERO prohibited pretrained imports (from_pretrained, NLLB, mBART, transformers AutoModel); custom engine type validation."),
        ("test_leakage.py", "1", "run_comprehensive_leakage_audit(): 0.00% exact, fuzzy, cross-direction, and tokenizer test split leakage."),
        ("Total Automated Tests", "50", "All 50 unit, architecture, purity, leakage, and API tests passing cleanly."),
    ]

    for r_idx, r_data in enumerate(data_74, start=1):
        for c_idx, val in enumerate(r_data):
            cell = t74.cell(r_idx, c_idx)
            cell.paragraphs[0].text = val
            cell.paragraphs[0].paragraph_format.line_spacing = 1.2
            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
            cell.paragraphs[0].runs[0].font.size = Pt(8.8)
            if r_idx == 10:
                cell.paragraphs[0].runs[0].font.bold = True


# ---------------------------------------------------------------------------
# CHAPTER 8: CONCLUSION AND FUTURE SCOPE
# ---------------------------------------------------------------------------

def build_chapter_8(doc, h):
    """Chapter 8: Conclusion and Future Scope (~2 pages)."""
    h["add_chapter_title"](doc, 8, "Conclusion and Future Scope")

    h["add_section_heading"](doc, "8.1", "Summary of Project Outcomes")
    h["add_p"](doc, "This project successfully designed, implemented, trained, benchmarked, and deployed TranslateMe, an authentic, from-scratch Multilingual Neural Machine Translation system connecting English, Hindi, Tamil, and Telugu across all 12 translation directions without utilizing any pretrained foundation checkpoints. Starting from a classical 27.97M Post-LN baseline (reaching 2.2957 validation loss), we modernized every Transformer sublayer into a 113.29M Asymmetric architecture (8-Encoder / 4-Decoder) combining Pre-LN RMSNorm, Rotary Position Embeddings (RoPE), SwiGLU gated FFNs, QK-Norm, LayerScale (0.1), Gemma-2 logit soft-capping (+/- 30.0), fused SDPA, linear KV-caching, and three-way tied embeddings.")

    h["add_p"](doc, "On preemptible Kaggle Dual Tesla T4 GPUs, our deterministic resumable DDP trainer (resumable_trainer.py and train_from_github.py) trained the 113.29M model across 137,500 optimizer steps (5 epochs), lowering un-smoothed validation cross-entropy loss to 1.0593 (perplexity 2.88). On independent zero-overlap held-out evaluation records using beam search (k=2), the model achieved a mean chrF++ of 43.71 (up to 65.19 on hi->en) and mean SacreBLEU of 10.26 (up to 34.22 on hi->en), with 0.0% empty generations and 0.0% repetition loops. Finally, the system was packaged into a containerized FastAPI + SQLite + PyMuPDF + React 18 full-stack application backed by 50 automated tests.")

    h["add_section_heading"](doc, "8.2", "Practical Engineering Applications")
    h["add_p"](doc, "TranslateMe demonstrates direct practical utility across three real-world deployment contexts:")

    h["add_bullet"](doc, "Users can translate conversational text and upload multi-page .pdf and .txt documents, preserving paragraph structure through PyMuPDF block extraction.", bold_prefix="1. Interactive Indic Web & Document Translation: ")
    h["add_bullet"](doc, "The Deep Learning Laboratory exposes real multi-head cross-attention matrices and loss curves, serving as an educational workbench for studying SVO-to-SOV word reordering and Dravidian subword segmentation.", bold_prefix="2. Educational and Research Interpretability: ")
    h["add_bullet"](doc, "The atomic checkpointing, pause.flag monitoring, LengthBucketBatchSampler, and complete optimizer/RNG restoration framework in resumable_trainer.py can be directly applied to any large-scale PyTorch training workload on time-limited cloud GPUs.", bold_prefix="3. Reusable Preemptible Training Infrastructure: ")

    h["add_section_heading"](doc, "8.3", "Current Limitations and Future Scope")
    h["add_p"](doc, "Honest academic assessment reveals four clear avenues for future research:")

    h["add_bullet"](doc, "Our fertility analysis revealed that Tamil (7.48 subwords/word) and Telugu (6.90 subwords/word) fragment roughly 5x more heavily than English (1.48 subwords/word) under shared ByteLevel BPE. Future work should construct temperature-sampled (T=5) vocabularies of 32k to 48k tokens to allocate equitable merge capacity to Dravidian agglutinative suffixes.", bold_prefix="1. Dravidian Subword Fertility Rebalancing: ")
    h["add_bullet"](doc, "Extending training across the full 5M+ Samanantar/IIT-Bombay/PMIndia mixture and benchmarking against the complete 1,012-sentence FLORES-200 devtest set will broaden lexical recall on rare colloquial idioms.", bold_prefix="2. Extended Multi-Epoch Scaling & FLORES-200: ")
    h["add_bullet"](doc, "Quantizing model weights to INT8/INT4 and implementing speculative decoding will reduce memory footprint from 432 MB to ~110 MB and lower Indic generation latency on edge devices.", bold_prefix="3. INT8 Quantization and Speculative Decoding: ")
    h["add_bullet"](doc, "Because the <2lang> control architecture is fully modular, the pipeline can be expanded cleanly to all 22 scheduled Indian languages (such as Bengali, Marathi, Kannada, Malayalam, and Gujarati) using the same multi-way clustering methodology.", bold_prefix="4. Expansion to All 22 Scheduled Indian Languages: ")


# ---------------------------------------------------------------------------
# REFERENCES
# ---------------------------------------------------------------------------

def build_references(doc, h):
    """References: 25 IEEE-formatted academic citations (~2-3 pages)."""
    p_ref_h = doc.add_paragraph()
    p_ref_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ref_h.paragraph_format.space_before = Pt(20)
    p_ref_h.paragraph_format.space_after = Pt(18)
    p_ref_h.paragraph_format.keep_with_next = True
    r_rh = p_ref_h.add_run("REFERENCES")
    r_rh.font.name = "Times New Roman"
    r_rh.font.size = Pt(16)
    r_rh.font.bold = True

    references = [
        "[1] A. Vaswani, N. Shazeer, N. Parmar, J. Uszkoreit, L. Jones, A. N. Gomez, L. Kaiser, and I. Polosukhin, 'Attention is all you need,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 30, pp. 5998-6008, 2017.",
        "[2] D. Bahdanau, K. Cho, and Y. Bengio, 'Neural machine translation by jointly learning to align and translate,' in International Conference on Learning Representations (ICLR), 2015.",
        "[3] M.-T. Luong, H. Pham, and C. D. Manning, 'Effective approaches to attention-based neural machine translation,' in Proceedings of the Conference on Empirical Methods in Natural Language Processing (EMNLP), pp. 1412-1421, 2015.",
        "[4] I. Sutskever, O. Vinyals, and Q. V. Le, 'Sequence to sequence learning with neural networks,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 27, pp. 3104-3112, 2014.",
        "[5] K. Cho, B. van Merrienboer, C. Gulcehre, D. Bahdanau, F. Bougares, H. Schwenk, and Y. Bengio, 'Learning phrase representations using RNN encoder-decoder for statistical machine translation,' in EMNLP, pp. 1724-1734, 2014.",
        "[6] R. Sennrich, B. Haddow, and A. Birch, 'Neural machine translation of rare words with subword units,' in Proceedings of the 54th Annual Meeting of the Association for Computational Linguistics (ACL), pp. 1715-1725, 2016.",
        "[7] C. Wang, K. Cho, and J. Gu, 'Neural machine translation with byte-level subwords,' in Proceedings of the AAAI Conference on Artificial Intelligence, vol. 34, no. 5, pp. 9154-9160, 2020.",
        "[8] M. Johnson, M. Schuster, Q. V. Le, M. Krikun, Y. Wu, Z. Chen, N. Thorat, F. Viegas, M. Wattenberg, G. Corrado, M. Hughes, and J. Dean, 'Google's multilingual neural machine translation system: Enabling zero-shot translation,' Transactions of the Association for Computational Linguistics (TACL), vol. 5, pp. 339-351, 2017.",
        "[9] O. Press and L. Wolf, 'Using the output embedding to improve language models,' in Proceedings of the 15th Conference of the European Chapter of the ACL (EACL), vol. 2, pp. 157-163, 2017.",
        "[10] B. Zhang and R. Sennrich, 'Root mean square layer normalization,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 32, pp. 12381-12392, 2019.",
        "[11] R. Xiong, Y. Yang, D. He, K. Zheng, S. Zheng, C. Xing, H. Zhang, Y. Lan, L. Wang, and T.-Y. Liu, 'On layer normalization in the transformer architecture,' in International Conference on Machine Learning (ICML), pp. 10524-10533, 2020.",
        "[12] J. Su, Y. Lu, S. Pan, A. Murtadha, B. Wen, and Y. Liu, 'RoFormer: Enhanced transformer with rotary position embedding,' Neurocomputing, vol. 568, art. 127063, 2024 (arXiv:2104.09864, 2021).",
        "[13] N. Shazeer, 'GLU variants improve transformer,' arXiv preprint arXiv:2002.05202, 2020.",
        "[14] M. Dehghani, J. Djolonga, B. Mustafa, P. Padlewski, J. Heek, J. Gilmer, A. Steiner, M. Caron, R. Geirhos, I. Alabdulmohsin, et al., 'Scaling vision transformers to 22 billion parameters,' in International Conference on Machine Learning (ICML), pp. 7480-7512, 2023.",
        "[15] H. Touvron, M. Cord, A. Sablayrolles, G. Synnaeve, and H. Jegou, 'Going deeper with image transformers,' in IEEE/CVF International Conference on Computer Vision (ICCV), pp. 32-42, 2021.",
        "[16] Gemma Team, M. Riviere, S. Pathak, P. G. Sessa, C. Hardin, S. Bhupatiraju, L. Hussenot, et al., 'Gemma 2: Improving open language models at a practical size,' arXiv preprint arXiv:2408.00118, 2024.",
        "[17] T. Dao, D. Y. Fu, S. Ermon, A. Rudra, and C. Re, 'FlashAttention: Fast and memory-efficient exact attention with IO-awareness,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 35, pp. 16344-16359, 2022.",
        "[18] J. Kasai, N. Pappas, H. Peng, J. Cross, and N. A. Smith, 'Deep encoder, shallow decoder: Reevaluating non-autoregressive machine translation,' in International Conference on Learning Representations (ICLR), 2021.",
        "[19] Y. Wu, M. Schuster, Z. Chen, Q. V. Le, M. Norouzi, W. Macherey, M. Krikun, Y. Cao, Q. Gao, K. Macherey, et al., 'Google's neural machine translation system: Bridging the gap between human and machine translation,' arXiv preprint arXiv:1609.08144, 2016.",
        "[20] K. Papineni, S. Roukos, T. Ward, and W.-J. Zhu, 'BLEU: a method for automatic evaluation of machine translation,' in Proceedings of the 40th Annual Meeting of the Association for Computational Linguistics (ACL), pp. 311-318, 2002.",
        "[21] M. Post, 'A call for clarity in reporting BLEU scores,' in Proceedings of the Third Conference on Machine Translation: Research Papers, pp. 186-191, 2018.",
        "[22] M. Popovic, 'chrF: character n-gram F-score for machine translation evaluation,' in Proceedings of the Tenth Workshop on Statistical Machine Translation, pp. 392-395, 2015.",
        "[23] M. Popovic, 'chrF++: words helping character n-grams,' in Proceedings of the Second Conference on Machine Translation, pp. 612-618, 2017.",
        "[24] J. Tiedemann, 'Parallel data, tools and interfaces in OPUS,' in Proceedings of the Eighth International Conference on Language Resources and Evaluation (LREC), pp. 2214-2218, 2012.",
        "[25] G. Gowda, P. Doddapaneni, R. Kunchukuttan, and M. Khapra, 'Samanantar: The largest publicly available parallel corpora collection for 11 Indic languages,' Transactions of the Association for Computational Linguistics (TACL), vol. 10, pp. 145-162, 2022.",
    ]

    for ref in references:
        p_ref = doc.add_paragraph()
        p_ref.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_ref.paragraph_format.line_spacing = 1.25
        p_ref.paragraph_format.space_before = Pt(2)
        p_ref.paragraph_format.space_after = Pt(4)
        p_ref.paragraph_format.left_indent = Inches(0.4)
        p_ref.paragraph_format.first_line_indent = Inches(-0.4)

        # Style bracketed index bold
        bracket_end = ref.find("]")
        if bracket_end != -1:
            r_idx = p_ref.add_run(ref[:bracket_end+1] + " ")
            r_idx.font.name = "Times New Roman"
            r_idx.font.size = Pt(11)
            r_idx.font.bold = True
            r_txt = p_ref.add_run(ref[bracket_end+2:])
            r_txt.font.name = "Times New Roman"
            r_txt.font.size = Pt(11)
        else:
            r = p_ref.add_run(ref)
            r.font.name = "Times New Roman"
            r.font.size = Pt(11)
