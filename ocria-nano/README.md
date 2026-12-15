---
library_name: liteparse
pipeline_tag: image-to-text
license: other
license_name: ocria-nano-license
license_link: LICENSE
language:
  - multilingual
tags:
  - ocr
  - pdf
  - markdown
  - document-parsing
  - tables
  - layout
  - onnx
  - cpu
  - liteparse
  - parsebench
---

<p align="center">
  <img src="assets/llamaindex-logo.png" alt="LlamaIndex" width="96"/>
</p>

<h1 align="center">OCRia-nano-1.5</h1>

<p align="center">
  <a href="https://www.llamaindex.ai/blog/introducing-ocria-nano-1-5">Blog post</a> ·
  <a href="https://arxiv.org/abs/2611.38018">Technical report</a> ·
  <a href="https://developers.llamaindex.ai/liteparse/guides/ocria-nano/">Docs</a> ·
  <a href="https://github.com/run-llama/liteparse">LiteParse</a> ·
  <a href="https://huggingface.co/llamaindex/OCRia-1">OCRia-1</a> ·
  <a href="https://github.com/run-llama/ParseBench">ParseBench</a>
</p>

OCRia-nano-1.5 is a 32M-parameter model pipeline for document parsing on CPU from [LlamaIndex](https://www.llamaindex.ai).
It pairs a detector–recognizer OCR stack with LayoutNet, a joint table and layout model, and it runs inside
[LiteParse](https://github.com/run-llama/liteparse), the open-source local document parser.

- **Accuracy:** 63.1 on [ParseBench-2](https://github.com/run-llama/ParseBench) and 78.3 on OmniParseBench. Compared
  with OCRia-nano-1.0, that is 5 to 8 points more on text across both benchmarks, 6 points more on ParseBench-2 tables,
  and nearly 11 points more on arXiv math pages in olmOCR-Bench. See [Benchmarks](#benchmarks).
- **Speed:** over 26 pages per second on a 16-vCPU machine, on CPU alone. See [Speed and cost](#speed-and-cost).
- **Tables and layout:** LayoutNet reads a 768×768 render of the page through an HGNetV2-B0 backbone to find tables,
  classify layout blocks (headings, lists, captions, page headers and footers) and set the reading order. An
  axial-attention head predicts each table's rows, columns, spanning headers and multi-line cells, including
  borderless grids.
- **Scripts:** a router sends each text line to one of four recognizers: Latin, CJK, right-to-left (Arabic, Hebrew),
  and a world-script model for about 17 more scripts. The recognizers read 48 px text crops and were retrained on a
  broader multilingual data mix.
- **CPU runtime, everywhere LiteParse runs:** the CLI, Python and Node.js on Linux, macOS and Windows, and the browser and
  edge runtimes through WebAssembly.

> [!NOTE]
> These are the model files LiteParse runs; they are not a standalone model with its own inference script. LiteParse
> renders the page, runs the detector, router and recognizers, merges the OCR text with the PDF text layer, runs
> LayoutNet, and writes Markdown or JSON with bounding boxes. Use them through LiteParse (see [Quickstart](#quickstart)).

<p align="center">
  <img src="assets/benchmarks_1_5.png" alt="Overall scores on ParseBench-2, OmniParseBench and olmOCR-Bench for LiteParse with OCRia-nano-1.5 and 1.0 on CPU, and PaddleOCR-VL-1.8 and Granite-Docling-v2-500M on GPU" width="860"/>
</p>

## Examples

Every example is a real document, parsed by LiteParse with OCRia-nano-1.5.

Several tables on one page, including spanning columns and multi-row headers, each with its grid reconstructed. The
overlay shows the detected rows, columns and cells (a ParseBench-2 page, table score 0.99):

<p align="center">
  <img src="assets/tables_1_5.png" alt="Table structure on an insurance expense form: three tables with multi-level spanning headers, each cell outlined and labelled with its row and column index" width="760"/>
</p>

Text detection on degraded scans, a stained form and a handwritten letter, with every text line boxed (OmniParseBench
pages, both passing every test):

<p align="center">
  <img src="assets/text_detection_1_5.png" alt="Text detection on a heavily stained immigration form and a scanned handwritten letter" width="860"/>
</p>

A multi-column document. LayoutNet labels each text block (headings, paragraphs, lists, page footers) and numbers them
in reading order:

<p align="center">
  <img src="assets/layout_1_5.png" alt="LayoutNet on a two-column citizenship guide: 47 blocks labelled and numbered in reading order" width="680"/>
</p>

## Quickstart

Install LiteParse (`pip install liteparse`, `npm i -g @llamaindex/liteparse` or `cargo install liteparse`), then pull
the models once. `lit models pull` downloads this repository's files and ONNX Runtime and checks every file against
its pinned sha256; after that, OCRia-nano-1.5 is LiteParse's OCR backend by default. LiteParse 2.23 and later run
OCRia-nano-1.5; if you used OCRia-nano-1.0 before, run `lit models pull ocria-nano` again after upgrading.

```bash
lit models pull ocria-nano                    # once: about 60 MB of models, plus ONNX Runtime
lit parse scan.pdf --format markdown          # OCR, tables and layout with OCRia-nano-1.5
lit parse scan.pdf --ocr-backend tesseract    # force Tesseract for one run
```

### Python

```python
from liteparse import LiteParse, models

models.pull("ocria-nano")
result = LiteParse(ocr_backend="ocria-nano", output_format="markdown").parse("scan.pdf")
print(result.text)
```

### Node.js

```typescript
import { LiteParse, models } from "@llamaindex/liteparse";

await models.pull("ocria-nano");
const result = await new LiteParse({ ocrBackend: "ocria-nano", outputFormat: "markdown" }).parse("scan.pdf");
console.log(result.text);
```

### Browser and edge (WebAssembly)

WASM and edge runtimes fully support OCRia-nano. You can also control which models download to minimize download sizes.

```typescript
import init, { LiteParse, OcriaNano } from "@llamaindex/liteparse-wasm";
await init();

const ocria = await OcriaNano.fromUrl();   // or { scripts: ["latin"], layout: false } for about 7 MB of models
const parser = LiteParse.withOcriaNano({ ocrEnabled: true, outputFormat: "markdown" }, ocria);
const result = await parser.parse(pdfBytes);
```

### Input

- PDFs, images and Office documents (through LiteParse's conversion)
- Pages render at 250 DPI for OCR by default (`--dpi` changes it).
- Language detection is automatic, the router in OCRia-nano picks a recognizer per line.

### Output

LiteParse's Markdown, text or JSON. With OCRia-nano-1.5:

| Content | How it is written |
|---|---|
| Tables | Markdown tables, or HTML with `colspan` / `rowspan` for spanning cells |
| Headings and lists | Markdown headings and list items, from LayoutNet's layout classes |
| Page headers and footers | removed from the Markdown by default, kept with `--keep-headers-footers` |
| Layout blocks | with `--extract-blocks`, JSON blocks (heading, paragraph, table, figure, ...) with boxes and links to their text items |
| Words and lines | JSON text items with bounding boxes and OCR confidence |

## How it works

| Model | File | Role | Parameters |
|---|---|---|---:|
| Line detector | `det.onnx` | segmentation map of text lines, RepVGG-style FPN | 0.45M |
| Script router | `router.onnx` | picks a recognizer per line crop, and detects upside-down lines | 0.04M |
| Latin recognizer | `rec_latin.onnx` | CTC over 48 px crops, int8, supports 818 characters | 4.62M |
| World-script recognizer | `rec_world.onnx` | CTC, about 17 scripts | 10.61M |
| RTL recognizer | `rec_rtl.onnx` | CTC, Arabic and Hebrew | 4.43M |
| CJK recognizer | `rec_cjk.onnx` | CTC, Chinese, Japanese and Korean | 5.18M |
| Recognizers for x86 without VNNI | `rec_latin.u8.onnx`, `rec_world.u8.onnx`, `rec_rtl.u8.onnx`, `rec_cjk.u8.onnx` | the same four recognizers with uint8 weights, identical output; LiteParse loads them on x86-64 CPUs without VNNI, where int8 weights lose accuracy to 16-bit saturation | (same) |
| LayoutNet | `tablenet.onnx` | HGNetV2-B0 image backbone + 6-layer transformer over text units: table, layout-block and reading-order relations, 13 layout classes | 6.28M |
| LayoutNet table grid head | `tablenet_axial.bin` | axial-attention head: rows, columns, spanning headers and multi-line cells per table | 0.43M |
| **Total** | | | **32.0M** |

The OCR stack is 25.3M parameters. LiteParse runs the ONNX models on ONNX Runtime natively and on
[tract](https://github.com/sonos/tract) in WebAssembly.

## Benchmarks

We report every category rather than one overall score: parsers are good at different things. The two GPU
vision-language models are 18–31x larger and are a reference point for what much larger models reach, not like-for-like
competitors. Bold marks the best CPU score.

| | LiteParse + OCRia-nano-1.5 | LiteParse + OCRia-nano-1.0 | PaddleOCR-VL-1.8 *(reference)* | Granite-Docling-v2-500M *(reference)* |
| --- | ---: | ---: | ---: | ---: |
| Runs on | CPU | CPU | GPU | GPU |
| Parameters | 32M | 8.2M | 0.99B¹ | 577M |
| Size | 55 MB | 31 MB | 2.05 GB¹ | 1.15 GB |
| **ParseBench-2** | | | | |
| overall | **63.14** | 60.76 | 74.54 | 62.64 |
| text | **74.77** | 69.49 | 77.31 | 71.23 |
| tables | **67.74** | 61.42 | 80.79 | 67.89 |
| layout | **74.19** | 72.76 | 74.81 | 78.66 |
| forms | **73.96** | 72.77 | 74.33 | 79.41 |
| formatting | 84.67 | **84.99** | 79.60 | 77.35 |
| charts | **3.50** | 3.14 | 60.41 | 1.28 |
| **OmniParseBench** | | | | |
| overall | **78.31** | 74.06 | 84.25 | 72.51 |
| text | **65.41** | 57.23 | 72.41 | 58.67 |
| tables | **76.72** | 73.97 | 88.86 | 66.39 |
| layout | **92.80** | 90.97 | 91.47 | 92.47 |
| **olmOCR-Bench** | | | | |
| overall | **64.0** | 61.2 | 81.7 | 71.5 |
| arxiv_math | **64.5** | 53.7 | 84.3 | 60.5 |
| baseline | **99.7** | 99.5 | 99.6 | 97.2 |
| headers_footers | **88.7** | 87.8 | 95.8 | 89.6 |
| long_tiny_text | **81.7** | 76.9 | 81.4 | 76.7 |
| multi_column | **73.5** | 71.8 | 82.6 | 71.5 |
| old_scans | **28.1** | 25.7 | 48.9 | 35.4 |
| old_scans_math² | 0.0 | 0.0 | 75.5 | 62.4 |
| table_tests | **75.9** | 74.6 | 85.6 | 78.7 |

¹ The full pipeline: a 0.96B VLM plus the PP-DocLayoutV4 layout model (~34M).
² LiteParse writes math as LaTeX by reading a PDF's embedded fonts. Scanned pages have no fonts to read, so it doesn't
yet recognize math on scans.

Benchmarks: ParseBench-2 (dataset v2.11, parse-bench 2.2.4), OmniParseBench v1.10.11, olmOCR-Bench (olmocr 0.4.27).
LiteParse was run with each benchmark's official adapter on a desktop CPU (`parse-bench run liteparse_ocria_nano`
reproduces our ParseBench-2 row); the OCRia-nano-1.0 column is LiteParse 2.22, the release that shipped it. On
ParseBench-2, the VLM scores are their official published outputs, re-scored on the same data; on OmniParseBench and
olmOCR-Bench they were served on NVIDIA L4 GPUs with each benchmark's reference server. Failed pages count as zero:
PaddleOCR-VL 2 and Granite-Docling 54 on OmniParseBench, Granite-Docling 36 on olmOCR-Bench.

## Speed and cost

Throughput on Modal CPU containers over 500 documents, half needing OCR and half born-digital:

| Modal container | Workers | Pages/s | $ per 1M pages |
|---|---:|---:|---:|
| 2 vCPU / 4 GiB | 4 | 5.24 | $6.70 |
| 4 vCPU / 8 GiB | 8 | 12.28 | $5.71 |
| 8 vCPU / 16 GiB | 16 | 18.48 | $7.59 |
| 16 vCPU / 32 GiB | 32 | 26.40 | $10.63 |

## License

The weights are released under the [OCRia-nano Model License](LICENSE), based on the AI Pubs Open RAIL-M license:

- **Free for research:** academic and non-profit research, teaching, evaluation and benchmarking by anyone (including
  publishing the results), and internal R&D that does not reach a product or production workflow.
- **Free for personal use, and for commercial use** by organizations under $2M in annual revenue and under $2M in
  total funding.
- **Commercial license needed** above those thresholds, and for any use in a document parsing, OCR or extraction
  product or service that competes with LlamaParse or LlamaCloud, whatever your size.

**Licensing:** anyone interested in licensing OCRia-nano may contact LlamaIndex at
[https://www.llamaindex.ai/contact](https://www.llamaindex.ai/contact).

You own your outputs. [LiteParse](https://github.com/run-llama/liteparse), which runs the models, is open source under
the Apache License 2.0 and is not covered by this license; ONNX Runtime (MIT), which LiteParse downloads to run them,
keeps its own license. See Attachment B of the license.

## Citation

```bibtex
@misc{ocrianano1,
      title={OCRia-nano-1: Fast, Accurate CPU Parsing with 8.1M Parameters}, 
      author={Logan Markewich and Simon Suo},
      year={2026},
      eprint={2611.38018},
      archivePrefix={arXiv},
      primaryClass={cs.CV},
      url={https://arxiv.org/abs/2611.38018}, 
}
```
