#!/usr/bin/env python3
"""
arxiv2slides.py

Example:
    python arxiv2slides.py https://arxiv.org/abs/2106.01345 --output slides.pptx
"""
from __future__ import annotations
import os
import re
import sys
import tarfile
import tempfile
import shutil
import argparse
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Tuple, Dict
import requests
import xml.etree.ElementTree as ET
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pdf2image import convert_from_path
from loguru import logger

# --- Data structures ---


@dataclass
class Figure:
    image_path: str  # Path to raster image (PNG/JPEG) ready for PPTX
    caption: Optional[str]
    source_paths: List[str]  # original filenames from archive (for reference)


# --- Components (single responsibility) ---


class ArxivDownloader:
    """Download an arXiv e-print source tarball and extract to a temp dir."""

    BASE_EPRINT = "https://arxiv.org/e-print/{}"

    def __init__(self, arxiv_id_or_url: str):
        self.id = self._normalize_id(arxiv_id_or_url)
        self.tmpdir = tempfile.mkdtemp(prefix="arxiv_src_")

    @staticmethod
    def _normalize_id(val: str) -> str:
        # Accept full URL or bare id
        m = re.search(r"(\d{4}\.\d{4,5}(v\d+)?)", val)
        if m:
            return m.group(1)
        # older style maybe 'astro-ph/0611234' etc.
        m2 = re.search(r"([a-z\-]+(?:\.[A-Z]+)?/\d{7}(v\d+)?)", val, re.I)
        if m2:
            return m2.group(1)
        # last fallback: assume the whole string is id
        return val

    def download_and_extract(self) -> str:
        url = self.BASE_EPRINT.format(self.id)
        r = requests.get(url, stream=True, timeout=30)
        if r.status_code != 200:
            logger.error(f"Failed to download e-print for {self.id}: HTTP {r.status_code}")
            sys.exit()
        tar_path = os.path.join(self.tmpdir, f"{self.id.replace('/', '_')}.tar.gz")
        with open(tar_path, "wb") as fh:
            for chunk in r.iter_content(1024 * 64):
                if chunk:
                    fh.write(chunk)
        # extract
        extract_dir = os.path.join(self.tmpdir, "extracted")
        os.makedirs(extract_dir, exist_ok=True)
        try:
            with tarfile.open(tar_path, "r:gz") as tar:
                tar.extractall(path=extract_dir)
        except Exception as e:
            logger.error(f"Failed to extract tar.gz: {e}")
            sys.exit()
        return extract_dir

    def cleanup(self) -> None:
        try:
            shutil.rmtree(self.tmpdir)
        except Exception:
            pass


class TexParser:
    """Find figure environments, includegraphics and captions in .tex files."""

    TITLE_RE = re.compile(r"\\title\{(.+?)\}", re.DOTALL)
    AUTHOR_RE = re.compile(r"\\author\{(.+?)\}", re.DOTALL)
    FIG_ENV_RE = re.compile(r"\\begin\{figure(?:\*|)\}(.+?)\\end\{figure(?:\*|)\}", re.DOTALL)
    # CAPTION_RE = re.compile(r'\\caption(?:\[[^\]]*\])?\{(.+?)\}', re.DOTALL)
    INCLUDE_RE = re.compile(r"\\includegraphics(?:\[[^\]]*\])?\{([^}]+)\}")

    def __init__(self, extracted_dir: str):
        self.extracted_dir = extracted_dir
        self.tex_sources = self._collect_tex_files()

    def _collect_tex_files(self) -> List[str]:
        texs = []
        for root, _, files in os.walk(self.extracted_dir):
            for f in files:
                if f.lower().endswith(".tex"):
                    texs.append(os.path.join(root, f))
        return texs

    def parse_title(self) -> Optional[str]:
        for tex in self.tex_sources:
            with open(tex, "r", encoding="utf-8", errors="ignore") as fh:
                content = fh.read()
            match = self.TITLE_RE.search(content)
            if match:
                title = match.group(1).strip()
                # remove LaTeX commands
                title = re.sub(r"\\[a-zA-Z]+\{[^}]*\}", "", title)
                return title
        return None

    def parse_first_author_from_tex(self) -> str | None:
        for tex in self.tex_sources:
            with open(tex, "r", encoding="utf-8", errors="ignore") as fh:
                content = fh.read()
            match = self.AUTHOR_RE.search(content)
            if match:
                authors_text = match.group(1).strip()
                # Split on common separators: ',', 'and'
                authors = re.split(r",| and ", authors_text)
                if authors:
                    first_author = authors[0].strip()
                    return f"{first_author} et al."
        return None

    def parse_first_author_from_arxiv(self, arxiv_id) -> str | None:
        """
        Query arXiv API for metadata; return 'FirstAuthor et al.' if successful.
        """
        # Use the Atom API endpoint
        api_url = f"https://export.arxiv.org/api/query?id_list={arxiv_id}"
        headers = {"User-Agent": "arxiv2slides-script/0.1 (your-email@example.com)"}
        resp = requests.get(api_url, headers=headers, timeout=30)
        if resp.status_code != 200:
            return None

        root = ET.fromstring(resp.text)
        # The Atom feed uses namespace; simplify search
        ns = {"atom": "http://www.w3.org/2005/Atom"}
        entry = root.find("atom:entry", ns)
        if entry is None:
            return None

        authors = entry.findall("atom:author/atom:name", ns)
        if not authors:
            return None
        first = authors[0].text.strip()
        # Optionally handle single author vs multiple
        if len(authors) > 1:
            return f"{first} et al."
        else:
            return first

    def parse_caption(self, fig_block: str) -> str | None:
        """Extract caption text handling nested braces."""
        start = fig_block.find(r"\caption")
        if start == -1:
            return None
        # skip optional [short] argument
        brace_pos = fig_block.find("{", start)
        if brace_pos == -1:
            return None
        depth = 0
        caption_chars = []
        for c in fig_block[brace_pos:]:
            if c == "{":
                depth += 1
                if depth == 1:
                    continue  # skip outer {
            elif c == "}":
                depth -= 1
                if depth == 0:
                    break
            caption_chars.append(c)
        caption = "".join(caption_chars).strip()
        return caption

    def parse_figures(self) -> List[Tuple[str, List[str]]]:
        r"""
        Return list of (caption_text_or_empty, list_of_graphics_paths-as-written-in-tex).
        The graphics paths are the raw strings inside \includegraphics{...} as found in the figure environment.
        """
        figures = []
        for tex in self.tex_sources:
            with open(tex, "r", encoding="utf-8", errors="ignore") as fh:
                content = fh.read()
            for fig_block in self.FIG_ENV_RE.findall(content):
                caption = self.parse_caption(fig_block)
                includes = self.INCLUDE_RE.findall(fig_block)
                includes = [inc.strip() for inc in includes if inc.strip()]
                if includes:
                    figures.append((caption, includes))
        return figures


class FigureResolver:
    """Resolve includegraphics paths (which may omit extensions) to actual files in extracted dir."""

    def __init__(self, extracted_dir: str):
        self.extracted_dir = extracted_dir
        # build a map basename->fullpath for quick lookup (allow duplicates handled by list)
        self.file_index = self._index_files()

    def _index_files(self) -> Dict[str, List[str]]:
        idx: Dict[str, List[str]] = {}
        for root, _, files in os.walk(self.extracted_dir):
            for f in files:
                key = f
                idx.setdefault(key, []).append(os.path.join(root, f))
                # also index by basename without extension
                name_no_ext = os.path.splitext(f)[0]
                idx.setdefault(name_no_ext, []).append(os.path.join(root, f))
        return idx

    def resolve(self, include_str: str) -> List[str]:
        """
        Given the include string from LaTeX (maybe 'figs/plot1' or 'plot1.pdf' or 'plot1'),
        return list of matching actual files (full paths). Order best-effort.
        """
        include_str = include_str.strip()
        # strip any surrounding braces/backslashes etc (already stripped)
        # Consider include_str may include path; find basename
        basename = os.path.basename(include_str)
        # try exact match first
        candidates = self.file_index.get(basename, []) + self.file_index.get(include_str, [])
        # also try without extension
        name_no_ext = os.path.splitext(basename)[0]
        candidates += self.file_index.get(name_no_ext, [])
        # deduplicate preserving order
        seen = set()
        out = []
        for c in candidates:
            if c not in seen:
                out.append(c)
                seen.add(c)
        return out


class ImageConverter:
    """
    Convert figure files to raster images suitable for insertion into PPTX.
    """

    def __init__(self, dpi: int = 500):
        self.dpi = dpi  # high DPI for quality

    def convert_to_png(self, src_path: str, output_dir: str) -> str:
        _, ext = os.path.splitext(src_path.lower())
        base = os.path.splitext(os.path.basename(src_path))[0]
        out_path = os.path.join(output_dir, f"{base}.png")

        try:
            if ext == ".pdf":
                # Use high DPI to avoid resolution loss
                pages = convert_from_path(src_path, dpi=self.dpi)
                pages[0].save(out_path, format="PNG")
                return out_path

            if ext in {".png", ".jpg", ".jpeg", ".tiff", ".bmp"}:
                img = Image.open(src_path).convert("RGB")
                img.save(out_path, "PNG")
                return out_path

            if ext == ".eps":
                # Use Ghostscript for more robust EPS handling
                eps_path = Path(src_path)
                png_path = convert_eps_to_png(eps_path, dpi=self.dpi)
                if png_path is None:
                    logger.error(f"Ghostscript failed to convert EPS: {src_path}")
                    sys.exit()
                # move to output_dir if needed
                final_path = os.path.join(output_dir, png_path.name)
                if png_path.parent != Path(output_dir):
                    shutil.move(png_path, final_path)
                else:
                    final_path = str(png_path)
                return final_path

            # Fallback for uncommon formats
            img = Image.open(src_path).convert("RGB")
            img.save(out_path, "PNG")
            return out_path

        except Exception as e:
            logger.error(f"Failed to convert {src_path}: {e}")
            sys.exit()


class PPTXBuilder:
    """Create a PowerPoint with one slide per figure."""

    def __init__(self, output_path: str, arxiv_url: str, overwrite: bool = False):
        if not Path(output_path).exists() or overwrite:
            self.prs = Presentation()
        else:
            self.prs = Presentation(output_path)
        # ensure a blank slide layout exists; prefer layout 6 or use blank fallback
        self.blank_layout = self._get_blank_layout()
        self.output_path = output_path
        self.arxiv_url = arxiv_url

    def _get_blank_layout(self):
        # try to find a blank slide layout
        for layout in self.prs.slide_layouts:
            # heuristics: layouts with no placeholders are blank
            if len(layout.placeholders) == 0:
                return layout
        # fallback to the last layout
        return self.prs.slide_layouts[6]

    def _check_duplicate_title_slide(self, title: str, subtitle: str | None) -> None:
        """Raise an error if a slide with identical title and subtitle exists."""
        for slide in self.prs.slides:
            slide_title = slide.shapes.title.text if slide.shapes.title else ""
            slide_subtitle = ""
            # check first placeholder for subtitle if exists
            if len(slide.placeholders) > 1:
                slide_subtitle = slide.placeholders[1].text if slide.placeholders[1].text else ""
            if slide_title == title and (subtitle is None or slide_subtitle == subtitle):
                logger.error(f"Duplicate slide detected in {self.output_path} with title '{title}'")
                sys.exit()

    def add_title_slide(self, title: str, subtitle: str | None = None) -> None:
        self._check_duplicate_title_slide(title, subtitle)
        title_slide_layout = self.prs.slide_layouts[0]
        slide = self.prs.slides.add_slide(title_slide_layout)
        slide.shapes.title.text = title
        if subtitle and len(slide.placeholders) > 1:
            slide.placeholders[1].text = subtitle

    def add_figure_slide(self, image_path: str, caption: Optional[str]) -> None:
        slide = self.prs.slides.add_slide(self.blank_layout)
        slide_width = self.prs.slide_width
        slide_height = self.prs.slide_height

        # Insert image: scale to fit with margins
        # Reserve about 1 inch margin
        left_margin = Inches(0.5)
        right_margin = Inches(0.5)
        top_margin = Inches(0.5)
        bottom_margin = Inches(1.5)  # leave space for caption

        max_w = slide_width - left_margin - right_margin
        max_h = slide_height - top_margin - bottom_margin

        # open image to get dimensions
        with Image.open(image_path) as im:
            img_w_px, img_h_px = im.size
            # pptx uses EMUs for sizes; but ratio is preserved by python-pptx when passing Inches
            # Determine scale to fit max_w x max_h
            img_ratio = img_w_px / img_h_px
            max_w_in = max_w / Inches(1)
            max_h_in = max_h / Inches(1)
            # compute target inches
            if img_w_px / img_h_px > (max_w_in / max_h_in):
                # limit by width
                target_w = max_w
                target_h = Inches(max_w_in / img_ratio)
            else:
                target_h = max_h
                target_w = Inches(max_h_in * img_ratio)

        # center image
        left = (slide_width - target_w) / 2
        top = top_margin
        slide.shapes.add_picture(image_path, left, top, width=target_w, height=target_h)

        # Add caption textbox below image
        # --- Caption textbox ---
        tx_left = left_margin
        tx_top = top + target_h + Inches(0.2)
        tx_width = slide_width - left_margin - right_margin
        tx_height = Inches(1.2)

        textbox = slide.shapes.add_textbox(tx_left, tx_top, tx_width, tx_height)
        tf = textbox.text_frame
        tf.word_wrap = True

        # Caption paragraph
        if caption:
            clean = self._simple_latex_to_text(caption)
            cp = tf.paragraphs[0]
            cp.text = clean
            cp.font.size = Pt(14)
        else:
            tf.paragraphs[0].text = ""

        # --- Hyperlink paragraph ---
        hp = tf.add_paragraph()
        hp.level = 1
        run = hp.add_run()
        run.text = "See arxiv"
        run.font.size = Pt(12)
        run.font.underline = True
        # run.font.color.rgb = RGBColor(0, 0, 255)
        run.hyperlink.address = self.arxiv_url

    @staticmethod
    def _simple_latex_to_text(s: str) -> str:
        s = re.sub(r"\$(?:[^$]|\$)*\$", "", s)
        s = re.sub(r"\\textbf\{([^}]*)\}", r"\1", s)
        s = re.sub(r"\\emph\{([^}]*)\}", r"\1", s)
        s = re.sub(r"\\cite\{[^}]*\}", "", s)
        s = re.sub(r"\\label\{[^}]*\}", "", s)
        s = re.sub(r"\\ref\{[^}]*\}", "", s)
        s = re.sub(r"[_\^\\{}]", " ", s)
        s = re.sub(r"\s+", " ", s).strip()
        return s

    def save(self):
        self.prs.save(self.output_path)


# --- Orchestration ---


def convert_eps_to_png(eps_path: Path, dpi: int = 300) -> Optional[Path]:
    """
    Convert an EPS file to PNG using Ghostscript.
    Returns the PNG path if successful, otherwise None.
    """
    if shutil.which("gs") is None:
        logger.info(f"[EPS conversion error] Ghostscript not found. Cannot convert {eps_path}")
        return None

    png_path = eps_path.with_suffix(".png")

    cmd = [
        "gs",
        "-dSAFER",
        "-dBATCH",
        "-dNOPAUSE",
        f"-r{dpi}",
        "-sDEVICE=pngalpha",
        f"-sOutputFile={png_path}",
        str(eps_path),
    ]

    try:
        subprocess.run(cmd, check=True, capture_output=True)
        return png_path
    except subprocess.CalledProcessError as e:
        logger.info(f"[EPS conversion error] Failed converting {eps_path}: {e}")
        return None


def build_pptx_from_arxiv(
    arxiv_id_or_url: str, output_pptx: str, dpi: int = 500, overwrite: bool = False
) -> str:
    downloader = ArxivDownloader(arxiv_id_or_url)
    converter = ImageConverter(dpi=dpi)
    try:
        extracted = downloader.download_and_extract()
        parser = TexParser(extracted)
        figures_info = parser.parse_figures()
        if not figures_info:
            logger.info("No figure environments with \\includegraphics found in .tex sources.")
        resolver = FigureResolver(extracted)

        # prepare temp dir for converted images
        img_out_dir = os.path.join(extracted, "converted_images")
        os.makedirs(img_out_dir, exist_ok=True)
        figures_for_ppt: List[Figure] = []

        for idx, (caption, includes) in enumerate(figures_info, start=1):
            resolved_paths = []
            for inc in includes:
                matches = resolver.resolve(inc)
                if matches:
                    resolved_paths.extend(matches)
            if not resolved_paths:
                logger.info(f"[Warning] Figure {idx}: could not resolve includes {includes}")
                continue
            # prefer first resolved path that successfully converts
            converted_images = []
            for src in resolved_paths:
                try:
                    png_path = converter.convert_to_png(src, img_out_dir)
                    converted_images.append((png_path, src))
                except Exception as ce:
                    logger.info(f"[Conversion warning] {ce}")
            if not converted_images:
                logger.info(
                    f"[Warning] Figure {idx}: could not convert any resolved files: {resolved_paths}"
                )
                continue
            # If multiple images (e.g., subfigures), choose first for slide, but keep originals in metadata
            chosen_png, chosen_src = converted_images[0]
            fig = Figure(
                image_path=chosen_png,
                caption=caption,
                source_paths=[p for _, p in converted_images],
            )
            figures_for_ppt.append(fig)

        # Build PPTX
        url = f"https://arxiv.org/abs/{downloader.id}"
        builder = PPTXBuilder(output_pptx, arxiv_url=url, overwrite=overwrite)

        title_text = parser.parse_title() or f"ArXiv ID: {downloader.id}"
        first_author_text = parser.parse_first_author_from_arxiv(downloader.id) or "Unknown Author"
        subtitle_text = f"{first_author_text}\n {url}"

        # Add title slide with duplicate check
        builder.add_title_slide(title_text, subtitle_text)

        if not figures_for_ppt:
            # Still create an empty PPTX with a title slide explaining nothing found
            slide = builder.prs.slides.add_slide(builder.prs.slide_layouts[0])
            title = slide.shapes.title
            subtitle = slide.placeholders[1] if len(slide.placeholders) > 1 else None
            title.text = "No figures found"
            if subtitle:
                subtitle.text = url
        else:
            for fig in figures_for_ppt:
                builder.add_figure_slide(fig.image_path, fig.caption)
        builder.save()
        logger.info(f"Saved PowerPoint to: {output_pptx}")
        return output_pptx
    finally:
        # Clean up downloader tmpdir (but keep output file)
        downloader.cleanup()


# --- CLI Entry Point ---


def main():
    ap = argparse.ArgumentParser(
        description="Extract figures and captions from arXiv tex sources into a PPTX."
    )
    ap.add_argument(
        "arxiv",
        help="arXiv URL or identifier (e.g. https://arxiv.org/abs/2106.01345 or 2106.01345)",
    )
    ap.add_argument("--output", "-o", help="Output PPTX filename", default="slides.pptx")
    ap.add_argument("--dpi", type=int, default=500, help="DPI for PDF/EPS rasterization")
    ap.add_argument(
        "--overwrite", action="store_true", default=False, help="Overwrite output file if it exists"
    )
    ap.add_argument("--verbose", "-v", action="store_true", help="Enable verbose logging")
    args = ap.parse_args()

    if args.verbose:
        logger.remove()
        logger.add(sys.stderr, level="INFO")

    try:
        build_pptx_from_arxiv(args.arxiv, args.output, dpi=args.dpi, overwrite=args.overwrite)
    except Exception as e:
        logger.error(f"Error: {e}")
        sys.exit()


if __name__ == "__main__":
    main()
