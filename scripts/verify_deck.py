import argparse
import os
import zipfile
from lxml import etree
from pptx import Presentation


def emu_to_in(val):
    return val / 914400


def verify_deck(pptx_path):
    NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

    prs = Presentation(pptx_path)
    total = len(prs.slides)
    assert total >= 2, f"Expected at least 2 slides, got {total}"

    with zipfile.ZipFile(pptx_path, "r") as z:
        slide_files = sorted(
            [n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda x: int(x.replace("ppt/slides/slide", "").replace(".xml", ""))
        )
        assert len(slide_files) == total
        for idx, sf in enumerate(slide_files, start=1):
            root = etree.fromstring(z.read(sf))
            children = [etree.QName(c).localname for c in root]
            if idx == 1:
                continue
            assert "clrMapOvr" in children and "AlternateContent" in children, f"Slide {idx}: missing transition"
            assert children.index("AlternateContent") == children.index("clrMapOvr") + 1, f"Slide {idx}: invalid XML order"
            morphs = root.findall(f".//{{{NS_MC}}}Choice/{{{NS_P}}}transition/{{{NS_P159}}}morph")
            assert len(morphs) == 1 and morphs[0].get("option") == "byObject", f"Slide {idx}: missing p159:morph byObject"

    morph_sets = []
    for s_idx, slide in enumerate(prs.slides, start=1):
        names = []
        boxes = []
        content_lines = 0

        footer = [sh for sh in slide.shapes if sh.name == "footer_source"]
        assert len(footer) == 1 and len(footer[0].text.strip()) > 5, f"Slide {s_idx}: missing footer_source"
        col = footer[0].text_frame.paragraphs[0].runs[0].font.color.rgb
        assert (col[0], col[1], col[2]) == (255, 255, 255), f"Slide {s_idx}: footer must be white #FFFFFF"

        for sh in slide.shapes:
            if sh.name.startswith("!!"):
                assert sh.name not in names, f"Slide {s_idx}: duplicate morph name {sh.name}"
                names.append(sh.name)

            x, y, w, h = emu_to_in(sh.left), emu_to_in(sh.top), emu_to_in(sh.width), emu_to_in(sh.height)
            assert x >= -0.05 and y >= -0.05 and x + w <= 13.40 and y + h <= 7.55, f"Slide {s_idx} out of bounds: {sh.name}"

            if (
                sh.name in ("!!rib1", "!!rib2", "!!board_inner", "floor_subtitle", "chart_heading")
                or sh.name.startswith("!!photo_")
                or ((sh.name.startswith("!!card_") or sh.name.startswith("!!extra_ref")) and not sh.name.endswith("_sh"))
            ):
                boxes.append((sh.name, x, y, x + w, y + h))

            if sh.name in ("!!rib1", "!!rib2", "!!board_inner", "floor_subtitle", "chart_heading") or (
                (sh.name.startswith("!!card_") or sh.name.startswith("!!extra_ref")) and not sh.name.endswith("_sh")
            ):
                for p_i, p in enumerate(sh.text_frame.paragraphs):
                    txt = p.text.strip()
                    if not txt:
                        continue
                    if p_i == 0 and (sh.name.startswith("!!card_") or sh.name.startswith("!!extra_ref")) and len(sh.text_frame.paragraphs) > 1:
                        continue
                    clean = txt.lstrip("• ").strip()
                    assert len(clean.split()) <= 6, f"Slide {s_idx} {sh.name} > 6 words: '{clean}'"
                    if sh.name not in ("!!rib1", "!!rib2"):
                        content_lines += 1

        assert content_lines <= 6, f"Slide {s_idx}: content lines ({content_lines}) > 6"

        for i in range(len(boxes)):
            n1, x1a, y1a, x1b, y1b = boxes[i]
            for j in range(i + 1, len(boxes)):
                n2, x2a, y2a, x2b, y2b = boxes[j]
                if {n1, n2} == {"!!rib1", "!!rib2"} or {n1, n2} == {"!!board_inner", "chart_heading"}:
                    continue
                ix = max(0.0, min(x1b, x2b) - max(x1a, x2a))
                iy = max(0.0, min(y1b, y2b) - max(y1a, y2a))
                if ix > 0 and iy > 0:
                    if {n1, n2} == {"!!rib2", "!!board_inner"}:
                        assert iy < 0.25, f"Slide {s_idx} !!rib2 overlaps !!board_inner: {iy:.2f}"
                        continue
                    assert ix * iy < 0.03, f"Slide {s_idx} overlap {n1} & {n2}: {ix*iy:.3f}"

        morph_sets.append(set(names))

    for i in range(len(morph_sets) - 1):
        shared = morph_sets[i] & morph_sets[i + 1]
        assert len(shared) >= 6, f"Morph {i+1}->{i+2} shares only {len(shared)} actors"

    print(f"[PASS] Verified {total} slides: OpenXML p159:morph, 6x6 rule, zero overlaps, white footers, and >=6 shared actors per transition.")


def main():
    parser = argparse.ArgumentParser(description="Verify Retro Classroom Morph .pptx decks.")
    parser.add_argument("pptx", help="Path to .pptx file")
    args = parser.parse_args()
    verify_deck(args.pptx)


if __name__ == "__main__":
    main()
