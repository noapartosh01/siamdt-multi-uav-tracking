# SiamDT for multi-UAV tracking (LTS-P)

Seminar project on multi-object tracking in video, Sapir College.

We take **SiamDT**, a thermal single-drone tracker from the Anti-UAV410 paper (IEEE TPAMI 2024), adapt it to track many drones at once, submit it to the Codabench competition *Beyond Strong Baseline: Multi-UAV Tracking Competition (LTS-P)*, and test one change: a confidence threshold on the output.

## Official results (98 test videos, 30/12/2026)

| Metric | Baseline (1210730) | Threshold 0.6 (1210735) | Change | Predicted change |
|---|---:|---:|---:|---:|
| HOTA | 0.34948 | **0.45655** | +0.10707 | +0.03 to +0.12 |
| DetA | 0.34347 | 0.55641 | +0.21294 | +0.07 to +0.20 |
| AssA | 0.36254 | 0.38174 | +0.01920 | |
| MOTA | -0.11956 | 0.63799 | +0.75755 | +0.35 to +0.65 |
| IDF1 | 0.37087 | 0.52243 | +0.15156 | |
| DetRe | 0.67904 | 0.62645 | -0.05259 | -0.07 to -0.01 |
| DetPr | 0.37503 | 0.70668 | +0.33165 | |
| Rank | 17 of 19 | 17 of 19 | | |

The direction was right for all four predicted metrics. HOTA and DetRe fell inside the predicted range; DetA and MOTA improved more than predicted. The threshold mainly improved detection. Association is still the weak part.

![Official metrics](results/competition/graph_official_metrics.png)

The threshold was chosen on 20 local validation videos, not on the official scores. Files named `local_*` are local measurements, not competition scores.

## What is ours and what is from the paper

- **From the paper:** the SiamDT architecture and the code it is built on.
- **Our adaptations, not part of the paper:** tracking several drones together, linking candidates to tracks, smaller anchors and image upscaling for tiny drones, training from scratch on the competition data (6,000 iterations), processing every 4th frame with linear interpolation, and the output threshold.

## Folders

- `code/SiamDT_MOT/`: competition code (`train_mot.py`, `track_mot.py`, `make_submission.py`, `eval_local.py`); see its README
- `code/siamdt_setup/`, `code/earlier_scripts/`: setup files, figure and slide scripts
- `results/competition/`: official and local scores, raw tracker output, both submission files, graphs
- `presentation/`: slides, videos and the scripts that build them
  - Latest deck: `מצגת סופית - גרסה 2 עם סרטונים.pptx` (speaker text is in the slide notes); clips in `media_final/clips/`
  - Challenge clips use competition training videos, not Anti-UAV410
- `docs/`: work log (including the prediction, recorded before the experiment), speaker scripts, study guide with questions and answers (Hebrew), planning documents

The trained weights, `siamdt_mot_fp16.pth`, are under **Releases**. Put the file in `results/competition/`.
The datasets are not included. Some scripts contain absolute paths (`F:\seminar`, `D:\siamdt`) that need changing on another computer.

## Credits

- Bo Huang et al., *Anti-UAV410: A Thermal Infrared Benchmark and Customized Scheme for Tracking Drones in the Wild*, IEEE TPAMI 2024. Original code: https://github.com/HwangBo94/Anti-UAV410
- Third-party code and dataset images remain the property of their authors, under their own terms.
