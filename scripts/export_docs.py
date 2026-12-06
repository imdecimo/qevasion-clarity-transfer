from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))


def docx_to_pdf(src: Path, dst: Path) -> None:
    import win32com.client

    app = win32com.client.Dispatch("Word.Application")
    app.Visible = False
    doc = app.Documents.Open(str(src.resolve()), ReadOnly=True)
    doc.SaveAs(str(dst.resolve()), 17)
    doc.Close(False)
    app.Quit()


def pptx_to_pdf(src: Path, dst: Path) -> None:
    import win32com.client

    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = 1
    pres = app.Presentations.Open(str(src.resolve()), WithWindow=False)
    pres.SaveAs(str(dst.resolve()), 32)
    pres.Close()
    app.Quit()


def main() -> None:
    report = Path(__file__).resolve().parents[1] / "report"
    for name in ["实验报告_对话问答回避检测与跨场景迁移分析.docx", "期末大作业_回答清晰度检测的跨场景迁移与数据效率.docx"]:
        src = report / name
        if src.exists():
            dst = src.with_suffix(".pdf")
            docx_to_pdf(src, dst)
            print(f"pdf: {dst}")
    src = report / "课堂展示_QEvasion论文介绍.pptx"
    if src.exists():
        dst = src.with_suffix(".pdf")
        pptx_to_pdf(src, dst)
        print(f"pdf: {dst}")


if __name__ == "__main__":
    main()
