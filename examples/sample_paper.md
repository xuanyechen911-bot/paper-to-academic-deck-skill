# Synthetic Paper: A Compact Method for Robust Example Classification

> Illustrative fixture created for Skill testing. The authors, venue, numbers, and claims are synthetic and must not be cited as real research.

Authors: A. Example, B. Example
Venue: Illustrative Methods Forum, 2026

## Abstract
Example classification is often limited by noisy labels and expensive models. We propose CompactClass, a lightweight framework that combines adaptive filtering with a small neural network. Across three synthetic benchmarks, CompactClass improves balanced accuracy by 5.1% over the strongest baseline while using 42% fewer parameters. These synthetic results illustrate the expected structure of an evidence-grounded deck.

## Introduction
Example classification remains difficult when labels are noisy and class imbalance is severe. Prior work relies on large annotated datasets and deep backbones, which makes deployment expensive in low-resource settings. We ask whether a compact model can retain accuracy with limited labels.

## Methods
We preprocess each batch with adaptive filtering and class-balanced sampling. CompactClass uses a four-layer encoder with residual connections. Training combines cross-entropy loss with a consistency regularizer. We evaluate on three synthetic benchmarks using five-fold cross-validation.

## Results
CompactClass achieves a balanced accuracy of 0.86 on benchmark A, compared with 0.82 for the baseline. On benchmark B, accuracy improves from 0.78 to 0.81, a 3.8% relative gain. Inference latency decreases by 27% on the same hardware. An ablation removes adaptive filtering and reduces accuracy by 3.1 percentage points.

## Discussion
These synthetic results suggest that preprocessing can substitute for some model capacity. However, the study is limited to three synthetic datasets. The method may not generalize to real-world images or to settings with severe distribution shift. Future work should test real datasets and additional modalities.

## Conclusion
CompactClass provides a compact and accurate approach for the illustrative task. The main takeaway is that adaptive filtering improves robustness with 42% fewer parameters. Code and configurations would be released to support reproduction.

Figure 1: Conceptual workflow of CompactClass. The diagram is schematic and is not a measured result.
