# -*- coding: utf-8 -*-
# 删除 docx 中 Word 内置多余样式，仅保留我们的样式；隐藏潜在样式不在样式库显示。
import sys, re, zipfile, shutil, os

KEEP = {
    "Normal", "DefaultParagraphFont", "TableNormal", "NoList",
    "BodyCN", "Heading1", "Heading2", "Heading3", "Caption", "TableText", "RefItem",
    "QtySymbol", "CaptionLabel", "Heading3Run",
}
MIN_LATENT = ('<w:latentStyles w:defLockedState="0" w:defUIPriority="99" '
              'w:defSemiHidden="1" w:defUnhideWhenUsed="1" w:defQFormat="0" w:count="380"/>')

def clean_styles_xml(xml):
    # 1) 替换 latentStyles 为最小隐藏版
    if "<w:latentStyles" in xml:
        xml = re.sub(r"<w:latentStyles[^>]*>.*?</w:latentStyles>", MIN_LATENT, xml, flags=re.S)
        xml = re.sub(r"<w:latentStyles[^>]*/>", MIN_LATENT, xml)
    # 2) 删除不在 KEEP 中的 <w:style> 块
    def repl(m):
        sid = re.search(r'w:styleId="([^"]+)"', m.group(0))
        return m.group(0) if (sid and sid.group(1) in KEEP) else ""
    xml = re.sub(r"<w:style\b.*?</w:style>", repl, xml, flags=re.S)
    return xml

def process(path):
    tmp = path + ".tmp"
    with zipfile.ZipFile(path, "r") as zin:
        names = zin.namelist()
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            kept = removed = 0
            for n in names:
                data = zin.read(n)
                if n == "word/styles.xml":
                    xml = data.decode("utf-8")
                    before = len(re.findall(r"<w:style\b", xml))
                    xml = clean_styles_xml(xml)
                    after = len(re.findall(r"<w:style\b", xml))
                    removed = before - after; kept = after
                    data = xml.encode("utf-8")
                zout.writestr(n, data)
    shutil.move(tmp, path)
    print(f"{os.path.basename(path)}: kept {kept} styles, removed {removed}")

for p in sys.argv[1:]:
    process(p)
