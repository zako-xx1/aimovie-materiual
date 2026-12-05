import csv
import json
import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

OUTPUT_DIR = r"C:\Users\26fa-042-ds\.gemini\antigravity\scratch\sheru-bhai-storyboard"
DOCX_FILE = os.path.join(OUTPUT_DIR, "Sheru_Bhai_Google_Flow_Image_Storyboard.docx")
JSON_FILE = os.path.join(OUTPUT_DIR, "flow_prompts.json")
CSV_FILE = os.path.join(OUTPUT_DIR, "flow_prompts.csv")

SHERU_DNA = (
    "Sheru Bhai (charismatic 34yo Indian boss, sharp trimmed beard, slicked-back dark hair, "
    "amber-tinted aviator sunglasses, heavy silver lion-crest ring)"
)
DYNA_MASKED_DNA = (
    "Dyna (mysterious figure in dark crimson-lined trench coat, black leather gloves, "
    "sleek silver fox-mask covering upper face)"
)
DYNA_UNMASKED_DNA = (
    "Devika aka Dyna (fierce 30yo Indian woman, subtle scar near cheekbone, sharp intense eyes, "
    "dark crimson-lined trench coat, tactical black turtleneck)"
)
CINEMA_TAG = "Shot on ARRI Alexa 35, anamorphic 35mm lens, shallow depth of field, 16:9 widescreen cinema frame, photorealistic, no text, no watermark"


def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=90, bottom=90, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_heading_styled(doc, text, level=1, color_rgb=(20, 33, 61)):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(17 if level == 1 else (13.5 if level == 2 else 11))
    run.font.color.rgb = RGBColor(*color_rgb)
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="12" w:space="4" w:color="FCA311"/>'
            f"</w:pBdr>"
        )
        pPr.append(pBdr)
    return p


def add_callout_box(doc, title, lines, bg_hex="F4F6F9", border_hex="14213D"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.2)
    set_cell_background(cell, bg_hex)
    set_cell_margins(cell, top=100, bottom=100, left=140, right=140)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    rt = p.add_run(title)
    rt.bold = True
    rt.font.name = "Calibri"
    rt.font.size = Pt(10.5)
    rt.font.color.rgb = RGBColor(20, 33, 61)
    for line in lines:
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(1)
        p2.paragraph_format.space_after = Pt(2)
        r = p2.add_run(line)
        r.font.name = "Calibri"
        r.font.size = Pt(9.2)
        r.font.color.rgb = RGBColor(35, 40, 50)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_simple_table(doc, headers, rows, col_widths, header_bg="14213D"):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    hdr = tbl.rows[0]
    trPr = hdr._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for i, h in enumerate(headers):
        c = hdr.cells[i]
        c.width = Inches(col_widths[i])
        set_cell_background(c, header_bg)
        set_cell_margins(c, top=80, bottom=80, left=100, right=100)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.2)
        r.font.color.rgb = RGBColor(255, 255, 255)
    for r_i, row_vals in enumerate(rows):
        row = tbl.rows[r_i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        bg = "F8FAFC" if r_i % 2 == 1 else "FFFFFF"
        for c_i, val in enumerate(row_vals):
            c = row.cells[c_i]
            c.width = Inches(col_widths[c_i])
            set_cell_background(c, bg)
            set_cell_margins(c, top=75, bottom=75, left=100, right=100)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"
            r.font.size = Pt(9)
            if c_i == 0:
                r.bold = True
                r.font.color.rgb = RGBColor(20, 33, 61)
            else:
                r.font.color.rgb = RGBColor(30, 35, 45)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_storyboard_clip_card(doc, clip, accent_hex="14213D"):
    """
    Renders one visual storyboard panel card for a 10-second clip:
    Left column (2.6 in): 16:9 Dark Cinema Frame Box (Image Slot + Shot Composition Guide + Filename)
    Right column (4.6 in): Image Prompt (Flow Create Image) + Flow Video Motion Prompt (Frames-to-Video) + Audio/VO
    """
    tbl = doc.add_table(rows=2, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, color="94A3B8", sz="6")

    # Row 0: Header spanning both columns
    hdr_row = tbl.rows[0]
    hdr_row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    merged_hdr = hdr_row.cells[0].merge(hdr_row.cells[1])
    merged_hdr.width = Inches(7.2)
    set_cell_background(merged_hdr, accent_hex)
    set_cell_margins(merged_hdr, top=70, bottom=70, left=110, right=110)
    hp = merged_hdr.paragraphs[0]
    hp.paragraph_format.space_after = Pt(0)
    hr = hp.add_run(
        f"CLIP {clip['clip_num']} ({clip['time']})  |  {clip['beat']}  |  File: {clip['filename']}"
    )
    hr.bold = True
    hr.font.name = "Calibri"
    hr.font.size = Pt(10)
    hr.font.color.rgb = RGBColor(255, 255, 255)

    # Row 1: Left = 16:9 Visual Storyboard Frame Slot, Right = Prompts & Audio
    body_row = tbl.rows[1]
    body_row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

    left_cell = body_row.cells[0]
    left_cell.width = Inches(2.65)
    left_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_background(left_cell, "0F172A")
    set_cell_margins(left_cell, top=110, bottom=110, left=110, right=110)

    lp1 = left_cell.paragraphs[0]
    lp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    lp1.paragraph_format.space_after = Pt(4)
    lr1 = lp1.add_run("[ 16:9 STORYBOARD FRAME ]")
    lr1.bold = True
    lr1.font.name = "Consolas"
    lr1.font.size = Pt(8.5)
    lr1.font.color.rgb = RGBColor(252, 163, 17)

    lp2 = left_cell.add_paragraph()
    lp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    lp2.paragraph_format.space_after = Pt(6)
    lr2 = lp2.add_run(clip["shot_type"])
    lr2.bold = True
    lr2.font.name = "Calibri"
    lr2.font.size = Pt(9.5)
    lr2.font.color.rgb = RGBColor(255, 255, 255)

    lp3 = left_cell.add_paragraph()
    lp3.alignment = WD_ALIGN_PARAGRAPH.LEFT
    lp3.paragraph_format.space_after = Pt(4)
    lr3 = lp3.add_run("Composition:\n" + clip["composition"])
    lr3.font.name = "Calibri"
    lr3.font.size = Pt(8.5)
    lr3.font.color.rgb = RGBColor(203, 213, 225)

    lp4 = left_cell.add_paragraph()
    lp4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    lp4.paragraph_format.space_after = Pt(0)
    lr4 = lp4.add_run(f"Flow Input: {clip['filename']}")
    lr4.font.name = "Consolas"
    lr4.font.size = Pt(7.8)
    lr4.font.color.rgb = RGBColor(148, 163, 184)

    right_cell = body_row.cells[1]
    right_cell.width = Inches(4.55)
    right_cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    set_cell_background(right_cell, "FFFFFF")
    set_cell_margins(right_cell, top=85, bottom=85, left=110, right=110)

    def add_labeled_block(cell, first_para, label, text, label_rgb, bg_note=False):
        p = cell.paragraphs[0] if first_para else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0 if first_para else 4)
        p.paragraph_format.space_after = Pt(2)
        rl = p.add_run(label + "\n")
        rl.bold = True
        rl.font.name = "Calibri"
        rl.font.size = Pt(8.8)
        rl.font.color.rgb = RGBColor(*label_rgb)
        rt = p.add_run(text)
        rt.font.name = "Calibri"
        rt.font.size = Pt(8.8)
        rt.font.color.rgb = RGBColor(30, 35, 45)

    add_labeled_block(
        right_cell,
        True,
        "1) STORYBOARD IMAGE PROMPT (Generate Start Frame / Keyframe):",
        clip["image_prompt"],
        (180, 83, 9),
    )
    add_labeled_block(
        right_cell,
        False,
        "2) GOOGLE FLOW VIDEO PROMPT (Frames-to-Video / Motion for 10s):",
        clip["flow_video_prompt"],
        (29, 78, 216),
    )
    add_labeled_block(
        right_cell,
        False,
        "3) DIALOGUE (VO) & SFX:",
        f"{clip['dialogue']}  |  SFX: {clip['sfx']}",
        (20, 83, 45),
    )

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def get_episodes_data():
    return [
        # ---------------- SERIES 1: SHERU BHAI LIFESTYLE ----------------
        {
            "series": "Sheru Bhai Lifestyle",
            "accent": "14213D",
            "scenario": 1,
            "ep": 1,
            "title": "Subah Ka Swag (The Morning Empire)",
            "logline": "Before the city wakes up, Sheru Bhai sets the tone—discipline, luxury, and street-level respect.",
            "bgm": "Slow heavy bass + sitar/trap fusion beat drop at 10s.",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "Hook & Rooftop Sunrise",
                    "filename": "S01_Ep01_Clip01.png",
                    "shot_type": "MCU -> Push-In | Golden Hour",
                    "composition": "FG: Heavy silver lion ring & steaming black coffee cup.\nMG: Sheru putting on amber aviators.\nBG: Hazy Mumbai skyline at sunrise.",
                    "image_prompt": f"{SHERU_DNA} wearing a crisp ivory kurta with a tailored dark bandhgala vest, standing on a luxury penthouse rooftop at golden sunrise, holding a steaming black espresso cup near his chin, city skyline glowing in warm morning mist behind him, warm rim lighting, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow cinematic camera push-in toward Sheru Bhai. He slowly lifts his amber aviators onto his face with his silver-ringed hand, steam rises gently from the espresso cup, golden morning breeze subtly moves his kurta collar, confident slight smirk.",
                    "dialogue": "Sheru (VO): \"Log alarm se uthte hain... humare naam se sheher jaagta hai.\"",
                    "sfx": "Distant city hum, porcelain clink, deep bass riser."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "Street Walk & SUV Entry",
                    "filename": "S01_Ep01_Clip02.png",
                    "shot_type": "Low-Angle Tracking | Morning Lens Flare",
                    "composition": "FG: Sheru striding forward center-frame.\nMG: Loyal wingman Chhotu holding open matte-black SUV door.\nBG: Heritage bazaar shopkeepers nodding.",
                    "image_prompt": f"{SHERU_DNA} wearing a tailored black blazer over ivory kurta, striding confidently down a sunlit Indian heritage street toward a matte-black luxury SUV whose door is held open by a 24yo wingman in a denim vest, local shopkeepers nodding respectfully in soft background, golden lens flare, {CINEMA_TAG}.",
                    "flow_video_prompt": "Low-angle Steadicam tracking backward as Sheru Bhai walks smoothly toward camera with authoritative swagger, adjusting his blazer cufflink; Chhotu gestures toward the open SUV door; warm sunlight flares across the lens.",
                    "dialogue": "Chhotu: \"Bhai, aaj ka schedule full tight hai!\" Sheru: \"Time apna hai, Chhotu.\"",
                    "sfx": "Heavy footsteps, beat drop, SUV unlock beep."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Tapri Cutting Chai Punchline",
                    "filename": "S01_Ep01_Clip03.png",
                    "shot_type": "Medium Close-Up | Warm Streetlight",
                    "composition": "FG: Small glass of steaming cutting chai held up.\nMG: Sheru smiling knowingly at camera.\nBG: Authentic roadside tea stall & smiling old owner.",
                    "image_prompt": f"Medium close-up of {SHERU_DNA} in black blazer over ivory kurta standing at an authentic Indian roadside cutting-chai tapri stall, holding a small clear glass of steaming masala chai, warm confident smirk looking toward camera, elderly tea vendor smiling in soft bokeh background, {CINEMA_TAG}.",
                    "flow_video_prompt": "Subtle whip-pan settle into medium close-up; Sheru clinks his chai glass lightly with the tea vendor's kettle edge, steam curls upward, then he turns his head slowly to lock eyes with the camera and smirks.",
                    "dialogue": "Sheru: \"Mehngi gaadiyan shauk hain... par asli aukaat tapri ki chai mein milti hai.\"",
                    "sfx": "Glass clink, kettle whistle, sharp bass boom."
                },
            ],
        },
        {
            "series": "Sheru Bhai Lifestyle",
            "accent": "14213D",
            "scenario": 2,
            "ep": 2,
            "title": "Chai Pe Charcha (The Deal Maker)",
            "logline": "Two rival factions pull weapons at a godown; Sheru Bhai walks in unarmed and closes the deal over chai.",
            "bgm": "Tense ticking percussion (0–15s) -> smooth orchestral swag (15–30s).",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "The Warehouse Standoff",
                    "filename": "S01_Ep02_Clip01.png",
                    "shot_type": "Wide Backlit Silhouette | Dust & Fog",
                    "composition": "FG: Two rival groups arguing over metal crates.\nMG: Beams of harsh light cutting dust.\nBG: Tall doorway silhouette of Sheru entering.",
                    "image_prompt": f"Dramatic wide shot inside a dusty Indian shipping warehouse at dusk, two rival gangster groups facing off angrily over metal shipping crates, harsh volumetric sunlight beams pouring through tall open warehouse doors illuminating the lone backlit silhouette of {SHERU_DNA} standing calmly at the entrance, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow dolly forward through the tense warehouse as dust motes float in volumetric light beams; the rival men freeze and turn their heads toward the doorway while Sheru's silhouette steps slowly forward into the light.",
                    "dialogue": "Rival: \"Kisne bulaya isko?!\" Chhotu (OS): \"Sheru Bhai ko bulaya nahi jaata...\"",
                    "sfx": "Metal clang, muffled shouting, heavy door slam echo."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "Pouring Chai Under Pressure",
                    "filename": "S01_Ep02_Clip02.png",
                    "shot_type": "Medium Shot | Warm Tungsten Bulb",
                    "composition": "FG: Steel thermos pouring steaming chai into 3 small glasses.\nMG: Sheru seated calmly on wooden crate.\nBG: Out-of-focus armed rivals watching.",
                    "image_prompt": f"Medium shot of {SHERU_DNA} in tailored dark jacket seated calmly on a wooden crate in the middle of a tense warehouse, pouring steaming hot masala chai from a steel thermos into three small glass cups on a crate, warm overhead tungsten bulb reflecting off his amber aviators, blurred rival men standing tensely in background, {CINEMA_TAG}.",
                    "flow_video_prompt": "Smooth slow orbital glide around Sheru Bhai as hot golden chai streams smoothly from the steel thermos into the glass, rich steam rising past his calm, unbothered face while background figures subtly shift.",
                    "dialogue": "Sheru: \"Goli chalane mein 1 second lagta hai... par dhandha 10 saal chalana ho toh chai peete hain.\"",
                    "sfx": "Hot tea pouring, ticking clock stops, dead silence."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Brass Lighter & Signed Deal",
                    "filename": "S01_Ep02_Clip03.png",
                    "shot_type": "Insert Macro -> OTS | Amber Grade",
                    "composition": "FG: Hand with silver lion ring snapping brass Zippo lighter.\nMG: Signed contract paper & chai glasses.\nBG: Rivals nodding in agreement.",
                    "image_prompt": f"Dramatic close-up of {SHERU_DNA}'s hand wearing heavy silver lion-crest ring snapping open a vintage brass lighter over a signed contract document and three chai glasses on a wooden crate, Sheru's sharp jawline and sunglasses partially visible, defeated rivals nodding respectfully in soft amber background, {CINEMA_TAG}.",
                    "flow_video_prompt": "Crisp macro motion: Sheru's thumb flicks the brass lighter wheel, a bright warm flame dances up for a moment before he snaps the lid shut; camera racks focus slightly back as rivals reach out to accept the chai glasses.",
                    "dialogue": "Sheru: \"50-50 deal. Kal subah 9 baje payment. Chai thandi mat karna.\"",
                    "sfx": "Metallic lighter click, heavy bass thump, outro chord."
                },
            ],
        },
        {
            "series": "Sheru Bhai Lifestyle",
            "accent": "14213D",
            "scenario": 3,
            "ep": 3,
            "title": "Raat Ka Raja (Midnight Drive & Drip)",
            "logline": "When the city sleeps, Sheru Bhai's midnight lifestyle begins—speed, tailored style, and silent dominance.",
            "bgm": "Synthwave + desi dholki-trap hybrid, deep V8 engine roar.",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "Underground Garage Ignition",
                    "filename": "S01_Ep03_Clip01.png",
                    "shot_type": "Low Front-3/4 Hero Shot | Neon Blue",
                    "composition": "FG: Wet concrete reflections & matte-black SUV headlights.\nMG: Sheru in velvet black jacket beside driver door.\nBG: Moody underground parking pillars.",
                    "image_prompt": f"Low-angle front-three-quarter cinematic shot in a sleek dark underground concrete parking garage, matte-black luxury muscle SUV with glowing sharp LED headlights reflecting on wet tarmac, {SHERU_DNA} wearing a tailored black velvet dinner jacket standing beside the open car door adjusting his cuff, cool cyan and amber neon reflections, {CINEMA_TAG}.",
                    "flow_video_prompt": "Low push-in toward the SUV grille as its sharp headlights flare brightly on; Sheru Bhai smoothly turns toward the driver seat and slides his sunglasses down slightly, light streaks reflecting across the glossy hood.",
                    "dialogue": "Sheru (VO): \"Din mein log kaam dekhte hain... raat ko sirf style chalta hai.\"",
                    "sfx": "Deep V8 engine roar, turbo spool, neon hum."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "Sea-Link Cruise & VIP Entry",
                    "filename": "S01_Ep03_Clip02.png",
                    "shot_type": "Tracking Walk | Night Bokeh",
                    "composition": "FG: Velvet VIP club rope unhooked.\nMG: Sheru walking straight through without stopping.\nBG: Glowing city club facade & luxury cars.",
                    "image_prompt": f"Cinematic night medium tracking shot outside an upscale Mumbai rooftop club entrance, {SHERU_DNA} in tailored black velvet jacket walking effortlessly straight past a red velvet VIP rope as two tall bouncers immediately unhook it and bow slightly, vibrant city traffic and neon bokeh lights behind, {CINEMA_TAG}.",
                    "flow_video_prompt": "Fast energetic Steadicam tracking backward ahead of Sheru Bhai; bouncers pull the velvet rope open just in time as Sheru walks straight past with a cool two-finger salute, neon club lights streaking across his jacket.",
                    "dialogue": "Bouncer: \"Evening, Sheru Bhai!\" (Sheru gives a silent two-finger salute.)",
                    "sfx": "Whoosh transition, muffled club bass opening up."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "VIP Sky Terrace Toast",
                    "filename": "S01_Ep03_Clip03.png",
                    "shot_type": "180° Orbital Arc | City Skyline Bokeh",
                    "composition": "FG: Crystal glass raised slightly toward lens.\nMG: Sheru in center against penthouse glass railing.\nBG: Sparkling night city skyline.",
                    "image_prompt": f"Cinematic medium portrait of {SHERU_DNA} in black velvet jacket standing on a luxury sky-lounge terrace at night, holding a cut-crystal glass of amber iced espresso, glittering metropolitan skyline bokeh lights glowing behind him, calm victorious half-smile, {CINEMA_TAG}.",
                    "flow_video_prompt": "Smooth 180-degree orbital camera arc around Sheru Bhai as city skyline lights swirl in deep bokeh behind him; he raises the crystal glass slightly in a silent toast toward camera.",
                    "dialogue": "Sheru: \"Bheed mein chalna aasaan hai... akela chamakna seekho.\"",
                    "sfx": "Crystal clink, echoing bass drop, fade out."
                },
            ],
        },
        {
            "series": "Sheru Bhai Lifestyle",
            "accent": "14213D",
            "scenario": 4,
            "ep": 4,
            "title": "Jaal Mein Sher (Cool Under Pressure)",
            "logline": "A rival traps Sheru Bhai inside a locked parking deck with 10 armed men—not realizing who owns the building.",
            "bgm": "Pulsing thriller synth (0–18s) -> triumphant brass hit (18–30s).",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "The Parking Deck Ambush",
                    "filename": "S01_Ep04_Clip01.png",
                    "shot_type": "Symmetrical Wide | Cold Fluorescent",
                    "composition": "FG: Lone Sheru standing calm center-frame.\nMG: Semicircle of 10 armed henchmen with sticks.\nBG: Heavy steel shutter slammed down.",
                    "image_prompt": f"Tense symmetrical wide cinematic shot inside a dimly lit concrete multi-level parking garage, heavy steel security shutter slammed shut in the background, ten intimidating henchmen holding wooden bats and metal rods forming a semicircle around lone {SHERU_DNA} standing completely calm in the center under cold flickering fluorescent lights, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow ominous dolly-in past the silhouettes of the surrounding henchmen toward Sheru Bhai standing motionless in the center; overhead fluorescent tube flickers rapidly, tension building.",
                    "dialogue": "Rival Boss: \"Aaj tera lifestyle yahin khatam, Sheru!\"",
                    "sfx": "Steel shutter crash, bats tapping floor, tense synth riser."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "The Unbothered Watch Check",
                    "filename": "S01_Ep04_Clip02.png",
                    "shot_type": "Tight Close-Up | Shallow DOF",
                    "composition": "FG: Luxury silver wristwatch & lion ring.\nMG: Sheru's calm smirking face.\nBG: Blurred silhouettes of goons.",
                    "image_prompt": f"Tight cinematic close-up of {SHERU_DNA} calmly raising his wrist to check a luxury silver chronograph watch, silver lion-crest ring visible, a subtle amused smirk on his face, reflections of surrounding shadowy goons visible in his amber aviator sunglasses, shallow depth of field, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow macro rack focus from the ticking silver wristwatch face up to Sheru's calm eyes behind his amber aviators; he taps a discreet earpiece once and lets out a faint knowing smirk.",
                    "dialogue": "Sheru: \"3... 2... 1... light band hone wali hai.\"",
                    "sfx": "Watch tick-tick-tick, subtle chuckle, power-down hum."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Crimson Lights & Table Flip",
                    "filename": "S01_Ep04_Clip03.png",
                    "shot_type": "Low-Angle Tilt-Up | Crimson Emergency Glow",
                    "composition": "FG: Sheru walking calmly toward camera.\nMG: Frozen shocked rival dropping bat.\nBG: 20 suited guards on upper concrete ramp in red light.",
                    "image_prompt": f"Dramatic parking garage bathed in deep crimson emergency lights after a blackout, twenty suited bodyguards standing imposingly along the upper concrete ramp above, rival boss frozen in shock lowering his bat as {SHERU_DNA} walks calmly forward toward the camera through red light haze, {CINEMA_TAG}.",
                    "flow_video_prompt": "Camera tilts rapidly from the upper ramp packed with Sheru's twenty guards down to Sheru Bhai striding calmly right past the stunned rival boss in slow motion, crimson emergency strobe pulsing.",
                    "dialogue": "Sheru: \"Jis building mein jaal bichhaya hai na... uske papers mere locker mein hain.\"",
                    "sfx": "Heavy breaker CLACK, orchestral brass hit, footsteps fading."
                },
            ],
        },
        {
            "series": "Sheru Bhai Lifestyle",
            "accent": "14213D",
            "scenario": 5,
            "ep": 5,
            "title": "Dil Aur Dimaag (The Real King)",
            "logline": "Sheru protects an elderly street vendor in the rain—then gets a chilling red phone alert teasing Dyna Ka Raaz.",
            "bgm": "Emotional piano + uplifting anthem -> eerie digital chime.",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "Rainy Market Injustice",
                    "filename": "S01_Ep05_Clip01.png",
                    "shot_type": "Low Puddle Shot -> Tilt Up | Rainy Street",
                    "composition": "FG: Bright orange marigolds scattered in rain puddle.\nMG: Black umbrella shielding elderly flower vendor.\nBG: Wet neon Indian street market.",
                    "image_prompt": f"Cinematic rainy Indian street market at dusk, bright orange marigold flowers scattered across wet asphalt puddles beside a tipped wooden cart, an elderly flower vendor kneeling anxiously as {SHERU_DNA} steps in holding a large black umbrella to shield the old man from pouring rain, warm streetlamp reflections, {CINEMA_TAG}.",
                    "flow_video_prompt": "Low shot starting on bright marigolds splashing in rain puddles, tilting smoothly upward to reveal Sheru Bhai holding his black umbrella steady over the elderly vendor while staring coldly off-frame toward the bullies.",
                    "dialogue": "Goon: \"Aye hero, side hat!\" (Rain pours; Sheru lowers umbrella slightly to reveal his face.)",
                    "sfx": "Cart clatter, heavy rain splash, sudden music pause."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "Silent Respect & Kindness",
                    "filename": "S01_Ep05_Clip02.png",
                    "shot_type": "Warm Medium Two-Shot | Streetlamp Glow",
                    "composition": "FG: Sheru placing thick envelope into vendor's hands.\nMG: Grateful smiling elderly man.\nBG: Frightened bullies picking up flowers in rain.",
                    "image_prompt": f"Warm emotional medium shot under golden streetlamps in pouring rain, {SHERU_DNA} gently placing a thick white envelope into the hands of a grateful smiling elderly Indian flower vendor while helping steady his cart, in soft background two chastised bullies nervously pick up fallen flowers, {CINEMA_TAG}.",
                    "flow_video_prompt": "Gentle push-in as Sheru Bhai hands the envelope with quiet respect and pats the elderly vendor's shoulder; raindrops glisten in the golden streetlamp backlight as piano music swells.",
                    "dialogue": "Sheru: \"Is sheher mein kisi ki mehnat zameen par giri... toh samajhna Sheru ko bura laga.\"",
                    "sfx": "Distant thunder rumble, warm emotional piano."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Hero Exit & Dyna Cliffhanger",
                    "filename": "S01_Ep05_Clip03.png",
                    "shot_type": "OTS Insert | Crimson Phone Glow",
                    "composition": "FG: Smartphone screen glowing crimson red in Sheru's hand.\nMG: Sheru standing beside matte-black SUV in rain.\nBG: Wet glowing city street.",
                    "image_prompt": f"Over-the-shoulder moody night shot in light rain beside a matte-black SUV, {SHERU_DNA} looking down at a smartphone in his silver-ringed hand whose screen casts an eerie crimson red glow onto his jawline, glowing red emblem silhouette on screen, wet city street bokeh ahead, {CINEMA_TAG}.",
                    "flow_video_prompt": "Camera tracks behind Sheru's shoulder as he pauses beside his SUV; his phone vibrates and lights up in ominous crimson red, casting red glow across his sunglasses as he turns his head slowly.",
                    "dialogue": "Sheru (VO): \"Lifestyle khatam... ab khel shuru.\" (Phone chimes ominously.)",
                    "sfx": "Anthem swell cut short, eerie crimson digital chime."
                },
            ],
        },
        # ---------------- SERIES 2: DYNA KA RAAZ ----------------
        {
            "series": "Dyna Ka Raaz",
            "accent": "781428",
            "scenario": 6,
            "ep": 1,
            "title": "Laal Lifafa (The Red Envelope)",
            "logline": "A blood-red envelope stamped with a gold 'D' appears inside Sheru's locked study—waking a 5-year-old ghost.",
            "bgm": "Eerie cello drone + distant thunder + heartbeat pulse.",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "Midnight Storm Delivery",
                    "filename": "S02_Ep01_Clip01.png",
                    "shot_type": "Slow Dolly-In | Lightning Noir",
                    "composition": "FG: Dark glass desk with blood-red wax-sealed 'D' envelope.\nMG: Venetian blind shadows.\nBG: Rainy lightning storm outside tall window.",
                    "image_prompt": f"Moody neo-noir dark executive study at midnight, dramatic blue-white lightning flashing through rain-streaked window venetian blinds onto a sleek black glass desk holding a single blood-red envelope sealed with a gold wax 'D' emblem, deep shadows, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow eerie dolly-in toward the dark glass desk; a sharp flash of lightning flickers across the venetian blinds, briefly illuminating the crimson envelope and casting long dramatic shadows across the room.",
                    "dialogue": "Chhotu (panicked): \"Bhai, security cameras 2 minute ke liye dead the... yeh kaun rakh gaya?\"",
                    "sfx": "Thunder crack, rain tapping window, low cello hum."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "Chess Queen & Encrypted Chip",
                    "filename": "S02_Ep01_Clip02.png",
                    "shot_type": "Macro -> Face Glow | Blue Laptop Light",
                    "composition": "FG: Opened red envelope, black chess queen, charred micro-chip.\nMG: Glowing open laptop.\nBG: Sheru's tense shadowed face.",
                    "image_prompt": f"Dramatic low-key medium close-up in dark study room, {SHERU_DNA} without sunglasses staring intently at an open glowing laptop screen, cold cyan code glow illuminating his sharp eyes, on the desk sits the torn crimson envelope beside a black chess queen piece and charred silver micro-chip, {CINEMA_TAG}.",
                    "flow_video_prompt": "Camera glides from the black chess queen on the desk up to Sheru's intense face lit by flickering cyan laptop light as decryption bars scroll across his pupils.",
                    "dialogue": "Laptop AI Voice: \"File 09 Unlocked. Subject: DYNA.\"",
                    "sfx": "Chess piece thud, rapid digital decryption beeps."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Sniper Red Dot Warning",
                    "filename": "S02_Ep01_Clip03.png",
                    "shot_type": "Close-Up | Crimson Reflection",
                    "composition": "FG: Sheru's sharp jawline bathed in red laptop glow.\nMG: Rainy dark window behind.\nBG: Faint red laser pinpoint on wet glass.",
                    "image_prompt": f"Intense neo-noir close-up of {SHERU_DNA} without sunglasses, jaw tightened in shock and focus as a harsh crimson screen glow hits his face in a dark room, through the rainy glass window behind him a faint tiny red laser pinpoint reflects on a raindrop, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow tense push-in on Sheru's eyes widening slightly in crimson screen light while a tiny red laser dot drifts across the wet window glass behind his shoulder and suddenly disappears.",
                    "dialogue": "Sheru (whisper): \"Dyna... zinda hai?\"",
                    "sfx": "Heartbeat thump, sharp metallic sting, cut to black."
                },
            ],
        },
        {
            "series": "Dyna Ka Raaz",
            "accent": "781428",
            "scenario": 7,
            "ep": 2,
            "title": "Purani Tasveer (Shadow From The Past)",
            "logline": "Inside his secret wall safe, Sheru finds a burnt 2019 photo—and realizes Dyna has been watching him for months.",
            "bgm": "Minimalist suspense synth + vinyl crackle + clockwork ticks.",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "The Burnt 2019 Photo",
                    "filename": "S02_Ep02_Clip01.png",
                    "shot_type": "Insert Close-Up | Warm Safe Light",
                    "composition": "FG: Sheru's hand holding half-burnt 2019 photograph.\nMG: Open hidden steel wall safe behind slid painting.\nBG: Dark study shadows.",
                    "image_prompt": f"Atmospheric close-up of {SHERU_DNA}'s silver-ringed hand pulling a half-burnt vintage 2019 photograph out of an open hidden steel wall safe behind a slid oil painting, warm interior safe light showing young Sheru standing beside a charred blurred figure wearing a gold 'D' pendant, {CINEMA_TAG}.",
                    "flow_video_prompt": "Camera pulls gently back from the charred edges of the 2019 photograph held in Sheru's steady hand, dust floating in the warm amber beam from the open wall safe.",
                    "dialogue": "Sheru (VO): \"2019 ki woh raat... jab sab jal gaya tha, mujhe laga kissa khatam.\"",
                    "sfx": "Safe dial click, crisp burnt paper rustle, distant fire echo."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "6-Month CCTV Stalking Reveal",
                    "filename": "S02_Ep02_Clip02.png",
                    "shot_type": "OTS Tablet Screen | Security Grid",
                    "composition": "FG: Wingman Chhotu pointing at rugged tablet.\nMG: Multi-frame grainy street CCTV stills showing masked figure.\nBG: Sheru leaning in closely.",
                    "image_prompt": f"Over-the-shoulder thriller shot in dark room, Chhotu holding a bright rugged tablet showing a 4-panel grid of grainy street CCTV camera stills with red target circles highlighting {DYNA_MASKED_DNA} lurking in crowds, {SHERU_DNA} leaning over Chhotu's shoulder analyzing the screen, {CINEMA_TAG}.",
                    "flow_video_prompt": "Handheld push-in toward the glowing tablet screen as CCTV frames zoom digitally onto the silver fox-mask hidden in the street crowds while Sheru leans sharply closer.",
                    "dialogue": "Chhotu: \"Bhai! Yeh pichle 6 mahine se har jagah aapke peeche tha!\"",
                    "sfx": "Camera shutter clicks, static hiss, rising suspense drone."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Rooftop Silhouette in Lightning",
                    "filename": "S02_Ep02_Clip03.png",
                    "shot_type": "Telephoto Long Shot | Stormy Night",
                    "composition": "FG: Rain-streaked balcony railing.\nMG: Pouring dark rain.\nBG: Opposite rooftop with masked Dyna under black umbrella.",
                    "image_prompt": f"Dramatic telephoto night shot looking across a rain-drenched city street from a balcony toward an opposite rooftop edge, {DYNA_MASKED_DNA} standing motionless in pouring rain holding a black umbrella, backlit by a bright blue lightning bolt in storm clouds, {CINEMA_TAG}.",
                    "flow_video_prompt": "Rapid zoom across pouring rain onto the distant rooftop silhouette; lightning flashes brightly revealing the silver fox-mask raising two fingers in a slow mocking salute before stepping back into pitch darkness.",
                    "dialogue": "Sheru: \"Gaadi nikaal, Chhotu. Aaj raaz khulega.\"",
                    "sfx": "Thunder boom, siren-like synth scream."
                },
            ],
        },
        {
            "series": "Dyna Ka Raaz",
            "accent": "781428",
            "scenario": 8,
            "ep": 3,
            "title": "Baarish Mein Mulakaat (Rooftop Confrontation)",
            "logline": "In torrential rain on an abandoned mill roof, Sheru finally confronts the masked Dyna face-to-face.",
            "bgm": "Heavy cinematic drums + storm roar + haunting violin motif.",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "Rooftop Face-Off",
                    "filename": "S02_Ep03_Clip01.png",
                    "shot_type": "Epic Wide | Neon Rainy Skyscraper",
                    "composition": "FG: Sheru bursting from rusted rooftop door.\nMG: Rain splashing off wet concrete roof.\nBG: Masked Dyna near ledge with neon city glow below.",
                    "image_prompt": f"Epic wide neo-noir shot on a rain-drenched Mumbai skyscraper rooftop at night, {SHERU_DNA} striding forward from a kicked-open rusted metal door facing {DYNA_MASKED_DNA} standing near the rooftop ledge with crimson-lined trench coat whipping in storm winds, red and cyan city neon mist glowing below, {CINEMA_TAG}.",
                    "flow_video_prompt": "Dynamic push-in across the wet rooftop as heavy rain lashes sideways; Sheru stalks toward Dyna while Dyna's crimson-lined trench coat whips dramatically in the storm wind.",
                    "dialogue": "Sheru: \"Bahut chhup-chhup khel liya! Kaun ho tum?!\"",
                    "sfx": "Door kick clang, howling storm wind, heavy rain."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "Slow-Mo Wrist Block",
                    "filename": "S02_Ep03_Clip02.png",
                    "shot_type": "Kinetic Close-Up | Slow-Mo Rain",
                    "composition": "FG: Gloved hand effortlessly catching Sheru's wrist.\nMG: Silver fox-mask dripping with red neon rain.\nBG: Blurred intense Sheru.",
                    "image_prompt": f"Dramatic action close-up in torrential night rain, {DYNA_MASKED_DNA} turning smoothly under crimson neon light and effortlessly catching {SHERU_DNA}'s extended wrist mid-strike, frozen crystalline water droplets suspended in air, intense standoff, {CINEMA_TAG}.",
                    "flow_video_prompt": "Ultra-smooth slow-motion action beat: raindrops hang suspended in crimson neon backlight as Dyna effortlessly locks Sheru's wrist, tilting the silver fox-mask calmly closer.",
                    "dialogue": "Dyna (modulated): \"Goli chalane se pehle... Dockyard Vault 47 dekh lena, Sheru.\"",
                    "sfx": "Rain slow-mo whoosh, leather snap, deep modulated voice."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Brass Key & Crimson Smoke",
                    "filename": "S02_Ep03_Clip03.png",
                    "shot_type": "Low Puddle Shot | Crimson Flare Smoke",
                    "composition": "FG: Antique brass key lying in glowing red puddle.\nMG: Thick crimson flare smoke engulfing rooftop.\nBG: Sheru alone reaching for the key.",
                    "image_prompt": f"Moody low-angle rooftop shot, an antique brass key resting in a rain puddle reflecting glowing red light, thick billowing crimson smoke flare engulfing the empty rooftop ledge behind it as {SHERU_DNA} bends down in background shadows, {CINEMA_TAG}.",
                    "flow_video_prompt": "Thick crimson flare smoke swirls violently across the wet rooftop, clearing slightly to reveal Dyna has completely vanished, leaving only the antique brass key glinting in the puddle as Sheru steps up.",
                    "dialogue": "Sheru: \"Vault 47... toh khel abhi shuru hua hai.\"",
                    "sfx": "Metallic key clink, flare hiss, dramatic bass slam."
                },
            ],
        },
        {
            "series": "Dyna Ka Raaz",
            "accent": "781428",
            "scenario": 9,
            "ep": 4,
            "title": "Dockyard Vault (The Double Cross)",
            "logline": "Using Dyna's brass key, Sheru breaks into Vault 47 and uncovers a betrayal—just before the trap snaps shut.",
            "bgm": "Dark industrial pulse + metallic echoes + betrayal sting.",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "Unlocking Vault 47",
                    "filename": "S02_Ep04_Clip01.png",
                    "shot_type": "Over-Shoulder Flashlight | Foggy Harbour",
                    "composition": "FG: Sheru turning brass key & shining flashlight.\nMG: Heavy rusted steel vault door painted '47'.\nBG: Foggy midnight harbour dockyard.",
                    "image_prompt": f"Moody foggy harbour dockyard warehouse at 2 AM, {SHERU_DNA} holding a bright tactical flashlight cutting through swirling mist as he unlocks a heavy rusted steel vault door stenciled '47' with an antique brass key, dramatic beam of light, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow tense push-in behind Sheru's shoulder as the heavy steel vault door '47' creaks open an inch, flashlight beam slicing into pitch-black dusty darkness inside.",
                    "dialogue": "Sheru (VO): \"Paanch saal pehle isi dockyard mein mera sab kuch loota gaya tha...\"",
                    "sfx": "Distant foghorn, heavy lock crunch, creaking steel door."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "The Confession Tape & Evidence Wall",
                    "filename": "S02_Ep04_Clip02.png",
                    "shot_type": "Medium Close-Up | Chiaroscuro",
                    "composition": "FG: Vintage reel-to-reel audio tape spinning.\nMG: Sheru frozen in shocked realization.\nBG: Corkboard wall of crime photos & red strings.",
                    "image_prompt": f"Dramatic chiaroscuro shot inside dark hidden vault, flashlight beam illuminating a wall of old crime dossiers, charred photos connected by red strings, and a vintage reel-to-reel tape recorder spinning on a metal table, {SHERU_DNA} without sunglasses listening in stunned realization, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow pan from the spinning tape reels up to Sheru's face as shock replaces anger—he realizes the truth behind the evidence board lit by his trembling flashlight.",
                    "dialogue": "Tape Voice: \"Sab ilzaam Dyna par daal do... Sheru kabhi sach nahi dhoond payega!\"",
                    "sfx": "Tape click, static hiss, shocking orchestral sting."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Vault Slam & Traitor Ambush",
                    "filename": "S02_Ep04_Clip03.png",
                    "shot_type": "POV Through Wired Glass | Crimson Alarm",
                    "composition": "FG: Slammed steel vault door & flashing red alarm strobe.\nMG: Small wired-glass door window.\nBG: Shadowy traitor lighting a match outside.",
                    "image_prompt": f"Claustrophobic thriller POV inside locked steel vault '47', harsh flashing red emergency alarm light inside, looking through a small reinforced wired-glass door slit where a shadowy smiling traitor outside holds a freshly struck burning match near the glass, {CINEMA_TAG}.",
                    "flow_video_prompt": "Sudden violent camera jolt as the steel vault door slams shut, red alarm beacons start flashing across the frame, and the shadowy traitor outside strikes a bright match up to the wired glass.",
                    "dialogue": "Traitor (OS): \"Sorry Sheru... Dyna ke saath tumhe bhi yahin dafan hona padega!\"",
                    "sfx": "BOOM steel slam, alarm siren, match strike, black screen."
                },
            ],
        },
        {
            "series": "Dyna Ka Raaz",
            "accent": "781428",
            "scenario": 10,
            "ep": 5,
            "title": "Aakhri Parda (The Final Reveal)",
            "logline": "Sheru escapes the exploding vault and corners Dyna in the neon mirror hall—where the mask finally drops.",
            "bgm": "High-octane action orchestra -> silence -> goosebump finale anthem.",
            "clips": [
                {
                    "clip_num": 1, "time": "00–10s", "beat": "Exploding Vault Breakout",
                    "filename": "S02_Ep05_Clip01.png",
                    "shot_type": "Action Slow-Mo | Orange Fireball",
                    "composition": "FG: Sheru rolling onto wet dockyard tarmac.\nMG: Shattered ventilation grate & flying sparks.\nBG: Massive orange fireball erupting from Vault 47.",
                    "image_prompt": f"Blockbuster action movie frame at night dockyard, {SHERU_DNA} in dusty black jacket rolling forward onto wet concrete as a massive orange fireball and flying sparks erupt from the exploding harbour warehouse vault behind him, dramatic backlight, {CINEMA_TAG}.",
                    "flow_video_prompt": "Explosive slow-motion tracking shot: bright orange flames and sparks blast outward behind Sheru as he rolls smoothly to his feet, brushing dust off his shoulder without looking back.",
                    "dialogue": "Sheru (VO): \"Aag se khelne ki galti... sabne ek hi baar ki hai.\"",
                    "sfx": "Metal grate shatter, massive explosion boom, ringing echo."
                },
                {
                    "clip_num": 2, "time": "10–20s", "beat": "The Mask Comes Off (Devika)",
                    "filename": "S02_Ep05_Clip02.png",
                    "shot_type": "Dramatic Close-Up | Neon Glass Hall",
                    "composition": "FG: Silver fox-mask dropping mid-air in slow-mo.\nMG: Unmasked Devika (Dyna) with fierce emotional eyes.\nBG: Shattered neon-lit glass factory mirrors.",
                    "image_prompt": f"Dramatic neon-lit abandoned glass mirror hall at night, {DYNA_UNMASKED_DNA} holding a silver fox-mask just pulled away from her face mid-drop, intense emotional fierce eyes locking onto camera, shattered mirrors reflecting cyan and crimson neon lights behind her, {CINEMA_TAG}.",
                    "flow_video_prompt": "Slow emotional dolly-in as Devika releases the silver fox-mask; it tumbles in slow motion toward the glass floor while her fierce eyes meet Sheru's in stunned silence.",
                    "dialogue": "Sheru: \"Devika...?!\" Dyna: \"Naam badal liya tha, Sheru... kyunki sach zinda rakhna tha.\"",
                    "sfx": "Music cuts dead, mask clattering on glass, sharp violin note."
                },
                {
                    "clip_num": 3, "time": "20–30s", "beat": "Back-to-Back Finale",
                    "filename": "S02_Ep05_Clip03.png",
                    "shot_type": "Heroic Rotating Two-Shot | Headlights Flood",
                    "composition": "FG: Sheru & Devika (Dyna) standing back-to-back.\nMG: Sheru slipping amber aviators back on.\nBG: Rival convoy headlights flooding shattered windows.",
                    "image_prompt": f"Heroic low-angle cinematic two-shot inside a shattered neon glass hall, {SHERU_DNA} slipping his amber aviators back on while standing shoulder-to-shoulder back-to-back with {DYNA_UNMASKED_DNA}, blinding white headlights of surrounding rival SUVs flooding through broken factory windows behind them in smoke, {CINEMA_TAG}.",
                    "flow_video_prompt": "Epic low-angle 120-degree rotating hero shot around Sheru Bhai and Devika (Dyna) standing back-to-back as blinding rival headlights flood through swirling dust and broken glass; Sheru adjusts his sunglasses with a lethal smirk.",
                    "dialogue": "Dyna: \"Ab bhi mere saath hai?\" Sheru: \"Sher akela ho ya do... shikaar toh hoga. Season 2 soon!\"",
                    "sfx": "Twin weapon clicks, massive bass-drop anthem, finale slam."
                },
            ],
        },
    ]


def build_all():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    episodes = get_episodes_data()

    # 1. Save machine-readable JSON & CSV prompt packs for automation
    ingredients = [
        {
            "id": "REF_SHERU",
            "filename": "Ref_Sheru_Bhai.png",
            "role": "Google Flow Ingredient (Protagonist Character Lock)",
            "image_prompt": (
                f"Character reference sheet portrait, {SHERU_DNA} wearing a tailored black blazer over a crisp ivory kurta, "
                f"standing against a clean neutral studio dark-gray backdrop, crisp front and 3/4 view clarity, {CINEMA_TAG}."
            ),
        },
        {
            "id": "REF_DYNA",
            "filename": "Ref_Dyna_Masked_Unmasked.png",
            "role": "Google Flow Ingredient (Enigma Character Lock)",
            "image_prompt": (
                f"Character reference portrait of {DYNA_UNMASKED_DNA} holding a sleek silver fox-mask in one gloved hand, "
                f"standing against a clean neutral dark studio backdrop, dramatic rim light, {CINEMA_TAG}."
            ),
        },
    ]

    export_records = []
    for ep in episodes:
        for c in ep["clips"]:
            export_records.append({
                "scenario": ep["scenario"],
                "series": ep["series"],
                "episode": ep["ep"],
                "episode_title": ep["title"],
                "clip_num": c["clip_num"],
                "timing": c["time"],
                "filename": c["filename"],
                "shot_type": c["shot_type"],
                "image_prompt": c["image_prompt"],
                "flow_video_prompt": c["flow_video_prompt"],
                "dialogue": c["dialogue"],
                "sfx": c["sfx"],
            })

    with open(JSON_FILE, "w", encoding="utf-8") as jf:
        json.dump({"ingredients": ingredients, "clips": export_records}, jf, indent=2, ensure_ascii=False)

    with open(CSV_FILE, "w", encoding="utf-8", newline="") as cf:
        writer = csv.DictWriter(cf, fieldnames=list(export_records[0].keys()))
        writer.writeheader()
        writer.writerows(export_records)

    # 2. Build Visual Flow Storyboard DOCX
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("SHERU BHAI — GOOGLE FLOW IMAGE + VIDEO STORYBOARD (10 SCENARIOS | 30 CLIPS)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8)
        hr.font.color.rgb = RGBColor(120, 125, 135)

        fp = section.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("Every Clip Card = [16:9 Storyboard Frame] + [Image Prompt] + [Google Flow Motion Prompt] + [VO & SFX]")
        fr.font.name = "Calibri"
        fr.font.size = Pt(8)
        fr.font.color.rgb = RGBColor(120, 125, 135)

    # Banner
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner.cell(0, 0)
    bc.width = Inches(7.2)
    set_cell_background(bc, "14213D")
    set_cell_margins(bc, top=200, bottom=200, left=200, right=200)
    bp1 = bc.paragraphs[0]
    br1 = bp1.add_run("SHERU BHAI: GOOGLE FLOW IMAGE STORYBOARD")
    br1.bold = True
    br1.font.name = "Calibri"
    br1.font.size = Pt(21)
    br1.font.color.rgb = RGBColor(252, 163, 17)

    bp2 = bc.add_paragraph()
    bp2.paragraph_format.space_before = Pt(4)
    bp2.paragraph_format.space_after = Pt(6)
    br2 = bp2.add_run("30 Storyboard Image Cards (16:9 Movie Frames) + Copy-Paste Image Prompts & Flow Video Prompts")
    br2.bold = True
    br2.font.name = "Calibri"
    br2.font.size = Pt(11.5)
    br2.font.color.rgb = RGBColor(255, 255, 255)

    bp3 = bc.add_paragraph()
    br3 = bp3.add_run(
        "Built specifically for Google Flow (Veo / Imagen): First generate the 2 Character Ingredient images below, "
        "then generate each clip's Start Frame using Prompt #1 (Image Prompt), upload that frame into Flow's 'Frames to Video' "
        "(with your Character Ingredients attached), and paste Prompt #2 (Google Flow Video Prompt) to animate each 10-second clip."
    )
    br3.font.name = "Calibri"
    br3.font.size = Pt(9.2)
    br3.font.color.rgb = RGBColor(220, 226, 235)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # How to use in Google Flow
    add_heading_styled(doc, "1. Google Flow Step-by-Step Setup & Character Ingredients", level=1)
    add_callout_box(
        doc,
        "How to Use Every Storyboard Card in Google Flow",
        [
            "Step 1 (Ingredients Lock): Generate the 2 Character Reference images below in Flow ('Create Image') and save them as Ingredients so Sheru Bhai and Dyna keep identical faces & outfits across all 30 clips.",
            "Step 2 (Storyboard Frame): For each 10-second clip card, paste '1) STORYBOARD IMAGE PROMPT' into Flow Create Image (16:9, no text) to produce the exact start frame image (e.g., S01_Ep01_Clip01.png).",
            "Step 3 (Animate in Flow): Switch to Flow 'Frames to Video', upload that Storyboard Frame image as your Start Frame, and paste '2) GOOGLE FLOW VIDEO PROMPT' (which drives only camera motion, acting, and physics).",
            "Step 4 (Assemble 30s Episode): Stitch Clip 1 (0–10s) + Clip 2 (10–20s) + Clip 3 (20–30s) with the listed VO/Dialogue & SFX.",
        ],
        bg_hex="EFF6FF",
        border_hex="1D4ED8",
    )

    add_simple_table(
        doc,
        ["Ingredient ID", "Role in Flow", "Master Character Reference Image Prompt (Generate First)"],
        [[ing["id"], ing["role"], ing["image_prompt"]] for ing in ingredients],
        [1.1, 1.8, 4.3],
    )

    # Master 10-Scenario Index
    add_heading_styled(doc, "2. 10-Scenario Master Index (30 Flow Image Cards Total)", level=1)
    add_simple_table(
        doc,
        ["Scenario", "Series & Ep", "Title", "Clip Image Filenames (10s Each)"],
        [
            [
                f"Scenario {ep['scenario']}",
                f"{ep['series']} — Ep {ep['ep']}",
                ep["title"],
                ", ".join(c["filename"] for c in ep["clips"]),
            ]
            for ep in episodes
        ],
        [0.9, 1.6, 1.9, 2.8],
    )

    # Render all 10 Episodes (30 Visual Storyboard Cards)
    current_series = None
    for ep in episodes:
        if ep["series"] != current_series:
            doc.add_page_break()
            current_series = ep["series"]
            sec_num = "3" if current_series == "Sheru Bhai Lifestyle" else "4"
            rgb = (20, 33, 61) if ep["accent"] == "14213D" else (120, 20, 40)
            add_heading_styled(
                doc,
                f"{sec_num}. {current_series.upper()} — Flow Storyboard Image Cards (Ep 1–5)",
                level=1,
                color_rgb=rgb,
            )

        rgb = (20, 33, 61) if ep["accent"] == "14213D" else (120, 20, 40)
        add_heading_styled(
            doc,
            f"Scenario {ep['scenario']} | {ep['series']} — Ep {ep['ep']}: {ep['title']} (30 Sec)",
            level=2,
            color_rgb=rgb,
        )
        add_callout_box(
            doc,
            f"Episode {ep['ep']} Director Brief",
            [f"Story: {ep['logline']}", f"Audio / BGM: {ep['bgm']}"],
            bg_hex="FFF8EB" if ep["accent"] == "14213D" else "FDF2F4",
            border_hex="FCA311" if ep["accent"] == "14213D" else "9B1C31",
        )
        for clip in ep["clips"]:
            add_storyboard_clip_card(doc, clip, accent_hex=ep["accent"])

    doc.save(DOCX_FILE)
    print("Generated:", DOCX_FILE)
    print("Generated:", JSON_FILE)
    print("Generated:", CSV_FILE)


if __name__ == "__main__":
    build_all()
