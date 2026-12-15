# Synthetic Demo Paper: Adaptive Thermal-Aware Scheduling for Edge Spectroscopy Nodes

## Abstract
We present a synthetic benchmark study evaluating Adaptive Thermal-Aware Scheduling (ATAS) on low-power edge spectroscopy nodes. Across 4 synthetic laboratory workloads (n = 30 runs each), ATAS reduces peak junction temperature by 11.4 C (74.2 C to 62.8 C) while maintaining 98.6% acquisition throughput and lifting mean SNR to 31.7 dB.

## 1. Motivation
Portable Raman spectrometers rely on passive cooling; continuous excitation pushes junction temperatures above 70 C, while fixed-duty throttling drops throughput to 84.1% and mean SNR to 26.4 dB.

## 2. Method
ATAS couples a 2-state RC thermal observer with adaptive integration windows targeting a 62.8 C thermal envelope.

## 3. Experimental Results (Synthetic Benchmark)
Table 1 and Figure 1 summarize performance from `sample_metrics.csv`:
- Fixed-Duty Baseline: Peak Temp 74.2 C, Throughput 84.1%, Mean SNR 26.4 dB (SD 0.8)
- Reactive Cutoff: Peak Temp 66.8 C, Throughput 91.2%, Mean SNR 28.9 dB (SD 0.6)
- ATAS (Ours): Peak Temp 62.8 C, Throughput 98.6%, Mean SNR 31.7 dB (SD 0.5)

## 4. Limitations
Current evidence relies on synthetic thermal-chamber emulation; multi-day outdoor battery aging trials remain future work.
