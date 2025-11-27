# arxiv2slides
`arxiv2slides` is a Python tool that extracts figures and their captions from an arXiv paper’s LaTeX source and compiles them into a PowerPoint presentation, creating one slide per figure.

<p align="center">
  <img src="assets/logo.png" />
</p>

## Installation
```bash
$ git clone https://github.com/jpdeleon/arxiv2slides.git
$ cd arxiv2slides
$ venv --python=3.12
$ source .venv/bin/activate
$ uv pip install -e .
```

## Usage
```bash
$ arxiv2slides https://arxiv.org/abs/2503.02227
```
This will create slides.pptx containing all figures from the paper with captions and a link to the arXiv entry.
The slides will be appended to the pptx file if it exists. Some large images cannot be converted unless you lower the `dpi` (default=500).

## Use cases
1. Conference or Seminar Presentations
* Quickly generate slides from recent arXiv papers without manually screenshotting or recreating figures.
* Ideal for academic talks, journal clubs, or teaching seminars.

2. Research Collaboration
* Share figure-based summaries with colleagues.
* Allows team members to quickly scan results without reading the full paper.

3. Literature Reviews
* Build a visual library of key figures across multiple papers.
* Helps compare methodologies, results, or visual trends in a research area.

4. Teaching and Outreach
* Use high-quality figures in lecture slides.
* Enables instructors to demonstrate recent research developments directly from original sources.

5. Data and Method Analysis
* Extract plots for deeper analysis or reproduction.
* Facilitates combining figures from multiple sources into a single presentation.

6. Automated Slide Generation
* For labs or research groups maintaining weekly reading sessions.
* Integrate into scripts to automatically generate slide decks from newly released arXiv papers.