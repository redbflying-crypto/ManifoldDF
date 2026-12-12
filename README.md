# A Manifold Distortion Field for Irregular Multivariate Time-Series Forecasting

Course materials for a 75-minute undergraduate lecture on **ManiDF**
(W. Zhu, B. Xu, Z. Shao, C. Yu, Y. Xu, F. Wang, [arXiv:2612.15218](https://arxiv.org/abs/2612.15218), 2026).
The lecture starts with the ideas and the geometry, then works down to a PyTorch implementation.

| What | Where |
|---|---|
| Slide deck (35 slides, timed speaker notes on every slide) | [`ManiDF_Lecture.pptx`](ManiDF_Lecture.pptx) |
| Instructor lecture notes (19 pages: plan, scripts, worked example, exercises with solutions, Q&A) | [`ManiDF_Lecture_Notes.docx`](ManiDF_Lecture_Notes.docx) |
| Python labs: data generator, distortion field, model, training, live-demo notebook | [`code/`](code) |
| Student web app: 8 interactive stops, plus the slides, notes and labs | [`docs/`](docs) |
| Figures and equation images used by the deck and notes | [`figures/`](figures) |

## The web app

`docs/index.html` is a self-contained web app for students:

- **Learn step by step**: eight interactive chalkboard stops, from a half-seen dog walk to the "aha".
  The holes in the data are information. Each stop has a live diagram and a predict-first question
  that unlocks the next one.
- **Slides**: the deck as images, with speaker notes.
- **Lecture notes**: the full notes as a web page.
- **Python labs**: the notebook with its recorded output, every source file, and the ablation results.

To host it, go to **Settings → Pages → Build and deployment**, choose *Deploy from a branch*, then branch `main` and folder `/docs`.
To try it locally, run `python -m http.server --directory docs` and open http://localhost:8000.

## Running the labs

```bash
pip install torch numpy matplotlib jupyter python-pptx python-docx pillow
cd code
python distortion_field.py          # prints the blackboard example (Section 4.4 of the notes)
jupyter notebook lecture_demo.ipynb # the live demo, about 1-2 minutes on a CPU
python train_demo.py                # full ablation: 4 variants x 3 seeds (about 16 min on a GPU)
```

The synthetic data are a hidden trajectory on a torus, seen through 8 sensors. Each sensor has its own
Poisson clock and outages, and there are global blackouts, which leaves about 85% of values missing.

## Rebuilding the materials

```bash
cd code
python make_figures.py && python make_equations.py   # figures/
python build_deck.py                                  # ManiDF_Lecture.pptx (reads results/ablation.json)
python build_notes.py                                 # ManiDF_Lecture_Notes.docx
python build_webapp.py                                # docs/: slides, notes and labs sections
```

`build_webapp.py` renders the slides through PowerPoint, so it needs Windows with Microsoft Office.
It also needs `pdftoppm` (Poppler) on the path.

## Read critically: things the lecture points out

- **Lemma 1, Appendix B.3 of the paper:** the proof uses ‖∫ẋ dt‖ ≥ ∫‖ẋ‖ dt, which is the triangle inequality the wrong way round.
  The statement holds for path length, not for displacement. The notes (Section 3.5) and slide 14 give a repair.
  The paper's main message does not depend on it.
- **Results:** ManiDF is best on 5 of 8 dataset-metric pairs in the paper's Table 1, and second on the other 3, often by small margins.
- **Our synthetic replication** (`code/results/ablation.md`) shows no measurable gain from the distortion field.
  The likely reason is that the toy data's missing values are random, so the pattern of holes carries no information.

## Credits and licence

- The paper's figures (`figures/paper_fig*.png`) belong to the paper's authors. They are reproduced with attribution for teaching.
- Three illustrations (`figures/nb_*.png`) come from a NotebookLM-generated overview deck made for the course.
- The official ManiDF implementation is at https://github.com/ICT-Weijie/ManiDF. The code here is an independent teaching
  re-implementation, and its differences from the official code are listed in Section 8 of the notes.
- Everything else is released under the Apache License 2.0 (see [`LICENSE`](LICENSE)).
