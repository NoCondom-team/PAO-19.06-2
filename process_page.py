#!/usr/bin/env python3
"""Clean index.html and inject text from text.docx."""

import re
import zipfile
import xml.etree.ElementTree as ET
from bs4 import BeautifulSoup, NavigableString, Tag

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


def parse_docx(path: str) -> list[str]:
    def para_text(para):
        parts = []
        for r in para.findall(".//w:r", NS):
            rpr = r.find("w:rPr", NS)
            bold = rpr is not None and rpr.find("w:b", NS) is not None
            italic = rpr is not None and rpr.find("w:i", NS) is not None
            chunks = []
            for t in r.findall("w:t", NS):
                if t.text:
                    chunks.append(t.text)
            for _ in r.findall("w:br", NS):
                chunks.append(" ")
            text = "".join(chunks)
            if not text:
                continue
            if bold:
                text = f"<b>{text}</b>"
            if italic:
                text = f"<i>{text}</i>"
            parts.append(text)
        return "".join(parts).strip()

    with zipfile.ZipFile(path) as zf:
        tree = ET.fromstring(zf.read("word/document.xml"))
    paras = []
    for p in tree.findall(".//w:body/w:p", NS):
        t = para_text(p)
        if t:
            paras.append(t)
    return paras


def split_semicolon_items(text: str) -> list[str]:
    return [x.strip() for x in text.split(";") if x.strip()]


def split_ingredients(text: str) -> list[str]:
    parts = re.split(
        r"(?=(?:Omega-3|Zinc|Vitamina D|Quercetina|Betacaroteno|Silicio|Curcumina)\b)",
        text,
    )
    out = []
    for part in parts:
        part = part.strip()
        if not part:
            continue
        if "—" in part:
            name, rest = part.split("—", 1)
            out.append(f"<b>{name.strip()}</b> —{rest}")
        else:
            out.append(part)
    return out


def split_figure_captions(text: str) -> list[str]:
    markers = [
        "Hombre, 42 años.",
        "«Manga psoriásica»",
        "Psoriasis generalizada:",
        "Artritis psoriásica",
        "Lesiones psoriásicas",
        "La forma más peligrosa",
    ]
    out = []
    for i, marker in enumerate(markers):
        start = text.find(marker)
        if start == -1:
            continue
        end = text.find(markers[i + 1], start + 1) if i + 1 < len(markers) else len(text)
        out.append(text[start:end].strip())
    return out


def split_good_captions(text: str) -> list[str]:
    markers = [
        "Hombre, 62 años.",
        "Hombre, 44 años.",
        "Hombre, 37 años.",
        "Hombre, 51 años.",
        "Hombre, 69 años.",
    ]
    out = []
    for i, marker in enumerate(markers):
        start = text.find(marker)
        if start == -1:
            continue
        end = text.find(markers[i + 1], start + 1) if i + 1 < len(markers) else len(text)
        out.append(text[start:end].strip())
    return out


def split_table_rows(text: str) -> list[tuple[str, str]]:
    rows = []
    for chunk in text.split("|"):
        chunk = chunk.strip()
        if "—" in chunk:
            label, value = chunk.rsplit("—", 1)
            rows.append((label.strip(), value.strip()))
    return rows


def split_effect_items(items: list[str]) -> list[str]:
    out = []
    for item in items:
        if ":" in item:
            head, body = item.split(":", 1)
            head = re.sub(r"</?b>", "", head)
            out.append(f"<b>{head.strip()}:</b>{body}")
        else:
            out.append(item)
    return out


def build_content_queue(p: list[str]) -> list[str]:
    q = []
    q.extend([p[3], p[4], p[5], p[6]])
    q.append(p[7] + "<br>" + p[8])
    q.extend([p[9], p[10], p[11], p[12], p[13]])
    q.append(p[14] + "<br><br>" + p[15])
    q.extend([p[16], p[17], p[18], p[19], p[20], p[21], p[22], p[23], p[24], p[25]])
    q.extend(split_semicolon_items(p[26]))
    q.extend([p[27], p[28]])
    q.extend(split_figure_captions(p[29]))
    q.append(p[30])
    q.extend([p[31], p[32], p[33]])
    q.append(p[34] + "<br><br>" + p[35])
    q.extend([p[36], p[37], p[38], p[39]])
    q.extend([p[41], p[42], p[43], p[44], p[45], p[46], p[47], p[48]])
    q.append(p[49] + "<br>" + p[50])
    q.extend([p[51], p[52], p[53], p[54]])
    q.extend(split_ingredients(p[55]))
    q.extend([p[56], p[57], p[58], p[59], p[60], p[61], p[62], p[63], p[64], p[65], p[66]])
    q.extend(split_effect_items(p[67:71]))
    q.extend([p[71], p[72], p[73], p[74], p[75], p[76]])
    for label, value in split_table_rows(p[77]):
        q.extend([label, value])
    q.extend([p[78], p[79], p[80], p[81], p[82], p[83], p[84]])
    q.extend(split_good_captions(p[85]))
    q.extend([p[86], p[87], p[88], p[90], p[91], p[92], p[93], p[94], p[95], p[96], p[97], p[98], p[99]])
    q.append(p[100] + " " + p[101])
    q.append(p[102])
    return q


def parse_comment(line: str) -> tuple[str, str, str]:
    m = re.match(r"(<b>.*?</b>)\s*\|\s*(\d{2}\.\d{2}\.\d{4})\s*(.*)", line, re.S)
    if not m:
        return "", "", line
    name = re.sub(r"</?b>", "", m.group(1)).strip()
    return name, m.group(2).strip(), m.group(3).strip()


def set_html(el: Tag, content: str):
    if not el or content is None:
        return
    imgs = el.find_all("img")
    el.clear()
    frag = BeautifulSoup(content, "html.parser")
    for child in list(frag.contents):
        el.append(child)
    for img in imgs:
        el.append(img)


def walk_main(node: Tag, elements: list[Tag]):
    for child in node.children:
        if not isinstance(child, Tag):
            continue
        if child.name == "style":
            continue
        if child.find_parent(class_="pachinoform") or child.find_parent(class_="comments-fb") or child.find_parent("form"):
            continue
        if child.name == "span" and "Figure-caption" in (child.get("class") or []):
            if child.get_text(strip=True):
                elements.append(child)
            continue
        if child.name in ("p", "h1", "h2", "h3", "figcaption"):
            if child.get_text(strip=True):
                elements.append(child)
            continue
        if child.name == "li" and child.get_text(strip=True):
            elements.append(child)
            continue
        if child.name == "td" and child.get_text(strip=True):
            elements.append(child)
            continue
        walk_main(child, elements)


def clean_html(raw: str) -> str:
    php_prefix = ""
    m = re.match(r"(<\?php.*?\?>\s*)", raw, re.S)
    if m:
        php_prefix = m.group(1)
        raw = raw[m.end() :]

    soup = BeautifulSoup(raw, "html.parser")

    html_tag = soup.find("html")
    if html_tag:
        for attr in list(html_tag.attrs):
            if attr.startswith("data-") or attr == "tracking":
                del html_tag[attr]
        html_tag["lang"] = "es"

    for tag in soup.find_all(["script", "noscript", "iframe"]):
        tag.decompose()

    for tag in soup.find_all("img"):
        if tag.get("height") == "1" and tag.get("width") == "1":
            tag.decompose()

    for meta in soup.find_all("meta"):
        blob = " ".join(
            [
                (meta.get("name") or "").lower(),
                (meta.get("http-equiv") or "").lower(),
                (meta.get("content") or "").lower(),
            ]
        )
        if "policy" in blob or "referrer" in blob:
            meta.decompose()

    for tag in soup.find_all(True):
        if tag.name == "style":
            continue
        for attr in list(tag.attrs):
            if attr.lower() in ("onclick", "target"):
                del tag[attr]

    html = php_prefix + str(soup)

    html = re.sub(r"(<a\b[^>]*\bhref=)(['\"])[^'\"]*\2", r'\1"#"', html, flags=re.I)
    html = re.sub(r"(<a\b[^>]*\bhref=)([^'\"\s>]+)", r'\1"#"', html, flags=re.I)
    html = re.sub(r"(<form\b[^>]*\baction=)(['\"])[^'\"]*\2", r'\1"#"', html, flags=re.I)
    html = re.sub(r"(<form\b[^>]*\baction=)([^'\"\s>]+)", r'\1"#"', html, flags=re.I)

    html = re.sub(r"&amp;", "&", html)
    html = re.sub(r"&nbsp;\s*&nbsp;", " ", html)
    html = re.sub(r"&nbsp;&nbsp;", " ", html)
    html = re.sub(r"&quot;&quot;", "&quot;", html)
    html = re.sub(r"\\u200b\\u200b", " ", html)
    html = re.sub(r"\u200b\u200b", " ", html)
    html = re.sub(r"<noscript[\s\S]*?</noscript>", "", html, flags=re.I)

    for token in ("fbevents", "fbq", "domonetization", "domon/dom", "history.location"):
        html = html.replace(token, "")

    return html


def apply_docx(soup: BeautifulSoup, paras: list[str]):
    p = paras
    queue = build_content_queue(p)

    title = soup.find("title")
    if title:
        set_html(title, p[0])

    h1 = soup.select_one("h1.title_h1")
    if h1:
        set_html(h1, p[0])

    subtitle = soup.select_one(".main-subtitle")
    if subtitle:
        set_html(subtitle, p[2])

    date_el = soup.select_one(".tdate")
    if date_el:
        set_html(
            date_el,
            '<span class="head-main-date-title">Publicado:</span>'
            '<span class="startdate" daysago="7" daysint="" format="day rus year, 09:36">'
            '<span class="startdate dateDayBefore" daysago="2" format="day/month/year">08.06.2026</span> / 09:36'
            "</span>",
        )

    main = soup.find("main")
    elements = []
    walk_main(main, elements)

    for el, content in zip(elements, queue):
        set_html(el, content)

    # Extra elements outside walker
    for span in main.find_all("span"):
        txt = span.get_text(strip=True)
        if "farmacia" in txt.lower() or "farmacii" in txt.lower() or "disponibil" in txt.lower():
            if span.find_parent("h2") is None and span.name == "span":
                set_html(span, p[89])
                break

    rev_name = main.select_one(".rev-block font b")
    if rev_name:
        set_html(rev_name, "Carlos Rivera, 49 años")

    epic = soup.find("img", id="epic")
    if epic:
        epic["alt"] = "Frank Suarez"

    # Form block
    form_title = soup.select_one(".pachinoform_title_text")
    if form_title:
        set_html(
            form_title,
            '<b>Formulario de pedido oficial</b> № <font class="number-me nowrap">19 962</font> de <font class="nowrap">20 000</font>',
        )
    form_order = soup.select_one(".pachinoform_order")
    if form_order:
        set_html(form_order, p[106])
    form_value = soup.select_one(".pachinoform_value")
    if form_value:
        set_html(form_value, p[107])
    form_footer = soup.select_one(".pachinoform_footer")
    if form_footer:
        set_html(form_footer, p[112])

    price_p = soup.select_one(".pachinoform_price p")
    if price_p:
        set_html(price_p, "Pida por")
    price_new = soup.select_one(".pachinoform_price_new")
    if price_new:
        price_new.clear()
        price_new.append("$59 USD")

    for fid, label in [("name-input", "Nombre"), ("phone-input", "Teléfono")]:
        lab = soup.select_one(f'label[for="{fid}"]')
        if lab:
            set_html(lab, label)
    name_input = soup.find("input", id="name-input")
    if name_input:
        name_input["placeholder"] = "Su nombre"
    phone_input = soup.find("input", id="phone-input")
    if phone_input:
        phone_input["placeholder"] = "Su número de teléfono"
        phone_input["title"] = "Formato: +1 XXX XXX XXXX. Verifique que el número sea correcto."
    submit = soup.select_one("button.button-submit")
    if submit:
        set_html(submit, "PEDIR")
    note = soup.select_one('form p[style*="font-size: 12px"]')
    if note:
        set_html(note, p[111])

    pre_cta = soup.select_one(".pre-cta")
    if pre_cta:
        set_html(pre_cta, p[103] + ' <span class="nowrap">№ <font class="number-me" style="border-bottom: 2px solid red">19 962</font></span>')

    cta_btn = soup.select_one(".pachino-btn")
    if cta_btn:
        set_html(
            cta_btn,
            '<font style="vertical-align: inherit; width: 100%; display: flex; justify-content: center;">'
            '<font style="vertical-align: inherit; color: white; background-color: red; padding: 20px 40px; border-radius: 10px;">'
            "Pida Yenki Derm con un 50% de descuento</font></font>",
        )

    comments_title = soup.select_one(".comments__header-title")
    if comments_title:
        set_html(comments_title, "COMENTARIOS:")

    comments = soup.select(".comments__item")
    for idx, item in enumerate(comments):
        if 114 + idx >= len(p):
            break
        name, date, body = parse_comment(p[114 + idx])
        name_el = item.select_one(".comments__item-name")
        content_el = item.select_one(".comments__item-content")
        date_el = item.select_one(".startdate")
        if name_el and name:
            set_html(name_el, name)
        if content_el and body:
            set_html(content_el, body)
        if date_el and date:
            set_html(date_el, date)

        replay = item.select_one(".comments__item-replay")
        if replay:
            set_html(replay, "Responder")

    popup_h4 = soup.select_one("#popup3 h4")
    if popup_h4:
        set_html(popup_h4, "Tiempo exacto de recuperación con «Yenki Derm»")
    popup_title = soup.select_one("#popup3 .issled-title")
    if popup_title:
        set_html(
            popup_title,
            "Los datos se recopilaron a partir de casos reales de pacientes que se recuperaron.",
        )


def main():
    with open("/workspace/index.html", encoding="utf-8") as f:
        raw = f.read()

    paras = parse_docx("/workspace/text.docx")
    cleaned = clean_html(raw)
    soup = BeautifulSoup(cleaned, "html.parser")
    apply_docx(soup, paras)

    out = str(soup)
    if not out.startswith("<?php") and "<?php" in out:
        pass
    elif raw.strip().startswith("<?php") and not out.startswith("<?php"):
        php = re.match(r"(<\?php.*?\?>\s*)", raw, re.S)
        if php:
            out = php.group(1) + out

    with open("/workspace/index.html", "w", encoding="utf-8") as f:
        f.write(out)

    q = build_content_queue(paras)
    from bs4 import BeautifulSoup as BS

    s = BS(open("/workspace/index.html", encoding="utf-8").read(), "html.parser")
    els = []
    walk_main(s.find("main"), els)
    print(f"Done. queue={len(q)} elements={len(els)} docx={len(paras)}")


if __name__ == "__main__":
    main()
