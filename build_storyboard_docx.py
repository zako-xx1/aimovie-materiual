import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

OUTPUT_DIR = r"C:\Users\26fa-042-ds\.gemini\antigravity\scratch\sheru-bhai-storyboard"
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "Sheru_Bhai_Movie_Automation_Storyboard.docx")


def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=130, right=130):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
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
    run.font.size = Pt(18 if level == 1 else (14 if level == 2 else 11.5))
    run.font.color.rgb = RGBColor(*color_rgb)
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="12" w:space="4" w:color="FCA311"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)
    return p


def add_callout_box(doc, title, body_lines, bg_hex="F4F6F9", border_hex="14213D"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.1)
    set_cell_background(cell, bg_hex)
    set_cell_margins(cell, top=120, bottom=120, left=160, right=160)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    r_title = p.add_run(title)
    r_title.bold = True
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(11)
    r_title.font.color.rgb = RGBColor(20, 33, 61)
    for line in body_lines:
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(1)
        p2.paragraph_format.space_after = Pt(2)
        r = p2.add_run(line)
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(40, 45, 55)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_styled_table(doc, headers, rows, col_widths, header_bg="14213D", zebra_bg="F8FAFC"):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, color="CBD5E1", sz="4")

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for idx, h_text in enumerate(headers):
        cell = hdr_row.cells[idx]
        cell.width = Inches(col_widths[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_background(cell, header_bg)
        set_cell_margins(cell, top=90, bottom=90, left=100, right=100)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(255, 255, 255)

    for r_idx, row_data in enumerate(rows):
        row = tbl.rows[r_idx + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        bg = zebra_bg if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            cell = row.cells[c_idx]
            cell.width = Inches(col_widths[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            if isinstance(val, list):
                first = True
                for label, text in val:
                    tp = p if first else cell.add_paragraph()
                    first = False
                    tp.paragraph_format.space_before = Pt(0)
                    tp.paragraph_format.space_after = Pt(2)
                    if label:
                        rl = tp.add_run(label + " ")
                        rl.bold = True
                        rl.font.name = "Calibri"
                        rl.font.size = Pt(9)
                        rl.font.color.rgb = RGBColor(20, 33, 61)
                    rt = tp.add_run(text)
                    rt.font.name = "Calibri"
                    rt.font.size = Pt(9)
                    rt.font.color.rgb = RGBColor(30, 35, 45)
            else:
                r = p.add_run(val)
                r.font.name = "Calibri"
                r.font.size = Pt(9)
                if c_idx == 0:
                    r.bold = True
                    r.font.color.rgb = RGBColor(20, 33, 61)
                else:
                    r.font.color.rgb = RGBColor(30, 35, 45)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_episode_block(doc, series_tag, ep_num, scenario_num, title, logline, bgm, hook, clips, accent_hex="14213D"):
    add_heading_styled(
        doc,
        f"Scenario {scenario_num} | {series_tag} — Episode {ep_num}: {title} (30 Sec)",
        level=2,
        color_rgb=(20, 33, 61) if accent_hex == "14213D" else (120, 20, 40),
    )
    add_callout_box(
        doc,
        f"Episode {ep_num} Movie Brief (3 Clips × 10 Seconds = 30 Seconds)",
        [
            f"Logline: {logline}",
            f"BGM / Soundscape: {bgm}",
            f"On-Screen Hook / Ending Caption: {hook}",
        ],
        bg_hex="FFF8EB" if accent_hex == "14213D" else "FDF2F4",
        border_hex="FCA311" if accent_hex == "14213D" else "9B1C31",
    )

    headers = ["Clip (10s)", "Visual Scene & Beat", "Camera / Lighting", "AI Video Prompt (Automation Ready)", "Dialogue (VO) & SFX"]
    col_widths = [0.85, 1.45, 1.15, 2.25, 1.40]
    rows = []
    for c in clips:
        rows.append([
            [("Clip " + str(c["num"]), f"({c['time']})\n{c['beat']}")],
            c["scene"],
            c["camera"],
            c["prompt"],
            [("VO/Dia:", c["dialogue"]), ("SFX:", c["sfx"])],
        ])
    add_styled_table(doc, headers, rows, col_widths, header_bg=accent_hex)


def build_document():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    doc = Document()

    # Page margins (0.65 in on all sides -> 7.2 in usable width on Letter)
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)

        # Header & Footer
        header = section.header
        hp = header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("SHERU BHAI — AI MOVIE AUTOMATION STORYBOARD (10 SCENARIOS | 10-SEC CLIPS)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8)
        hr.font.color.rgb = RGBColor(120, 125, 135)

        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("Sheru Bhai Lifestyle (Ep 1–5) & Dyna Ka Raaz (Ep 1–5) • 30s Episodes • 10s Clip-Wise Production Blueprint")
        fr.font.name = "Calibri"
        fr.font.size = Pt(8)
        fr.font.color.rgb = RGBColor(120, 125, 135)

    # Cover / Title Banner
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bcell = banner.cell(0, 0)
    bcell.width = Inches(7.2)
    set_cell_background(bcell, "14213D")
    set_cell_margins(bcell, top=220, bottom=220, left=220, right=220)
    bp1 = bcell.paragraphs[0]
    bp1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    br1 = bp1.add_run("SHERU BHAI: CINEMATIC AI VIDEO AUTOMATION")
    br1.bold = True
    br1.font.name = "Calibri"
    br1.font.size = Pt(22)
    br1.font.color.rgb = RGBColor(252, 163, 17)

    bp2 = bcell.add_paragraph()
    bp2.paragraph_format.space_before = Pt(4)
    bp2.paragraph_format.space_after = Pt(6)
    br2 = bp2.add_run("10-Scenario Master Storyboard | 2 Movie-Style Web Series (5 Episodes × 30 Sec Each) | 10-Second Clip-Wise Breakdown")
    br2.bold = True
    br2.font.name = "Calibri"
    br2.font.size = Pt(12)
    br2.font.color.rgb = RGBColor(255, 255, 255)

    bp3 = bcell.add_paragraph()
    br3 = bp3.add_run(
        "Designed for automated AI movie production (Midjourney/Flux + Kling/Runway/Veo + ElevenLabs + FFmpeg/CapCut). "
        "Every 30-second episode is engineered like a theatrical mini-movie split into three seamless 10-second clips: "
        "Clip 1 (0–10s Hook & Setup) -> Clip 2 (10–20s Escalation/Twist) -> Clip 3 (20–30s Climax/Cliffhanger)."
    )
    br3.font.name = "Calibri"
    br3.font.size = Pt(9.5)
    br3.font.color.rgb = RGBColor(220, 226, 235)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # Production Spec Summary Table
    add_styled_table(
        doc,
        ["Series / Track", "Total Scenarios / Episodes", "Episode Length", "Clip Breakdown", "Genre & Visual Tone"],
        [
            [
                "Series 1: Sheru Bhai Lifestyle",
                "Scenarios 1–5 (5 Episodes)",
                "30 Seconds / Ep",
                "3 Clips × 10 Sec (15 Clips)",
                "Action-Swag / Mass-Cinema Drama — Warm golden hour, luxury-desi grit, crisp slow-motion.",
            ],
            [
                "Series 2: Dyna Ka Raaz",
                "Scenarios 6–10 (5 Episodes)",
                "30 Seconds / Ep",
                "3 Clips × 10 Sec (15 Clips)",
                "Neo-Noir Mystery Thriller — Rain-slicked neon alleys, shadows, crimson accents, suspense.",
            ],
            [
                "TOTAL AUTOMATION PACK",
                "10 Scenarios (10 Episodes)",
                "300 Sec (5 Mins)",
                "30 Clips × 10 Sec Each",
                "Consistent Character Seed + Movie-Style Continuity Across All 10 Episodes.",
            ],
        ],
        [1.55, 1.35, 1.0, 1.3, 2.0],
        header_bg="1D3557",
    )

    # Section 1: Character Bible & Automation Lock
    add_heading_styled(doc, "1. Character Bible & AI Automation Visual Lock", level=1)
    add_styled_table(
        doc,
        ["Entity / Element", "Consistent Visual DNA (Paste into AI Prompts)", "Voice / Personality / Props"],
        [
            [
                "Sheru Bhai (Protagonist)",
                "Charismatic 34-year-old Indian boss, sharp trimmed beard, slicked-back dark hair, amber-tinted aviator sunglasses, tailored black/ivory bandhgala or leather jacket over crisp kurta, heavy silver lion-crest ring, calm intense eyes, cinematic film grain.",
                "Deep calm baritone (Hinglish). Speaks less, lands punchlines. Signature props: Brass lighter, cutting chai glass, matte-black vintage SUV / cruiser.",
            ],
            [
                "Dyna (Mystery Antagonist / Enigma)",
                "Mysterious figure in a dark crimson-lined trench coat, half-shadowed face or silver fox-mask (revealed in Ep 5 as a sharp-eyed ex-ally), sleek gloves, holding a gold-embossed 'D' emblem locket / encrypted drive.",
                "Calm, modulated, cryptic voice. Never wastes a move. Leaves red envelopes & chess pieces as calling cards.",
            ],
            [
                "Sidekick: Chhotu / Bunty",
                "Loyal 24-year-old street-smart wingman in denim vest and earpiece, expressive reactions, fast-talking energy.",
                "Fast Hinglish delivery, provides comic relief & exposition in 2-second beats.",
            ],
            [
                "Automation Style Tag",
                "\"Shot on ARRI Alexa 35, anamorphic 35mm lens, shallow depth of field, Bollywood neo-noir color grade, high contrast, 24fps cinematic motion, photorealistic, 9:16 vertical frame.\"",
                "Keep identical seed/character reference image across all 10s clips for face & wardrobe lock.",
            ],
        ],
        [1.4, 3.4, 2.4],
    )

    # Section 2: 10-Scenario Master Matrix
    add_heading_styled(doc, "2. Master 10-Scenario Storyboard Map", level=1)
    add_styled_table(
        doc,
        ["Scenario #", "Series & Episode", "Episode Title", "30-Second Dramatic Arc (3 × 10s Clips)"],
        [
            ["Scenario 1", "Lifestyle — Ep 1", "Subah Ka Swag (Morning Empire)", "0–10s: Rooftop sunrise & lion-ring flex → 10–20s: Street walk & crowd respect → 20–30s: Deals a lesson over cutting chai."],
            ["Scenario 2", "Lifestyle — Ep 2", "Chai Pe Charcha (The Deal Maker)", "0–10s: Tense warehouse standoff → 10–20s: Sheru enters calmly & pours chai → 20–30s: One quiet line flips the rival."],
            ["Scenario 3", "Lifestyle — Ep 3", "Raat Ka Raja (Midnight Drive)", "0–10s: Matte-black cruiser ignition → 10–20s: High-speed neon flyover & luxury club entry → 20–30s: VIP table toast & boss rule."],
            ["Scenario 4", "Lifestyle — Ep 4", "Jaal Mein Sher (Cool Under Trap)", "0–10s: Surrounded by goons in parking lot → 10–20s: Checks watch & smiles → 20–30s: Reveals his men already own the building."],
            ["Scenario 5", "Lifestyle — Ep 5", "Dil Aur Dimaag (The Real King)", "0–10s: Poor kid's cart knocked over by bullies → 10–20s: Sheru steps in & pays double → 20–30s: Crown-worthy exit & Lifestyle finale."],
            ["Scenario 6", "Dyna Ka Raaz — Ep 1", "Laal Lifafa (The Red Envelope)", "0–10s: Rainy night delivery of a red 'D' envelope → 10–20s: Sheru opens encrypted chip → 20–30s: Screen flashes 'DYNA IS BACK'."],
            ["Scenario 7", "Dyna Ka Raaz — Ep 2", "Purani Tasveer (Ghost From Past)", "0–10s: Secret locker opens in vintage study → 10–20s: Burnt 2019 photo & CCTV glitch → 20–30s: Chhotu spots Dyna's silhouette outside."],
            ["Scenario 8", "Dyna Ka Raaz — Ep 3", "Baarish Mein Mulakaat (Rooftop)", "0–10s: Thunder & rooftop chase → 10–20s: Face-off with masked Dyna → 20–30s: Dyna drops a brass key & vanishes in smoke."],
            ["Scenario 9", "Dyna Ka Raaz — Ep 4", "Dockyard Vault (The Double Cross)", "0–10s: Brass key unlocks abandoned dock vault → 10–20s: Truth files show betrayal wasn't Dyna's fault → 20–30s: Vault door slams shut—ambush!"],
            ["Scenario 10", "Dyna Ka Raaz — Ep 5", "Aakhri Parda (The Final Reveal)", "0–10s: Sheru breaks ambush & enters neon hall → 10–20s: Mask comes off—shocking identity → 20–30s: Unlikely alliance & Season 2 cliffhanger."],
        ],
        [0.9, 1.3, 1.75, 3.25],
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: SERIES 1 — SHERU BHAI LIFESTYLE (EP 1–5)
    # =========================================================================
    add_heading_styled(doc, "3. Series 1: SHERU BHAI LIFESTYLE (Episodes 1–5 | 30 Sec Each)", level=1)

    lifestyle_eps = [
        {
            "ep": 1, "scen": 1, "title": "Subah Ka Swag (The Morning Empire)",
            "logline": "Before the city wakes up, Sheru Bhai sets the tone—discipline, luxury, and street-level respect.",
            "bgm": "Slow heavy bass + sitar/trap fusion beat drop at 10s, crisp morning ambience.",
            "hook": "\"Sher subah jaldi uthta hai, kyunki jungle uska hai.\" (Ep 1/5)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "Hook & Awakening",
                    "scene": "Golden sunrise over a Mumbai/Delhi skyline rooftop. Close-up of a heavy silver lion-ring tapping a steaming black coffee cup, then Sheru Bhai puts on amber aviators in slow motion.",
                    "camera": "Extreme close-up on ring → slow push-in 35mm medium shot. Warm golden-hour rim light.",
                    "prompt": "Cinematic 9:16 shot, charismatic 34yo Indian boss Sheru Bhai on luxury rooftop at golden sunrise, putting on amber aviator sunglasses, silver lion ring, crisp ivory kurta, shallow DOF, ARRI Alexa look, 24fps.",
                    "dialogue": "Sheru (VO): \"Log alarm se uthte hain... humare naam se sheher jaagta hai.\"",
                    "sfx": "Distant city hum, porcelain clink, deep bass riser."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "Lifestyle Flex & Respect",
                    "scene": "Sheru walks down from his penthouse lobby to a bustling heritage lane. Shopkeepers nod respectfully; his matte-black SUV door opens automatically as he adjusts his cufflinks.",
                    "camera": "Low-angle Steadicam tracking shot following Sheru's stride, lens flare.",
                    "prompt": "Low-angle tracking shot, Sheru Bhai in tailored black blazer over kurta walking confidently through lively Indian heritage street, people nodding in respect, matte black luxury SUV parked ahead, golden light.",
                    "dialogue": "Chhotu: \"Bhai, aaj ka schedule full tight hai!\" Sheru: \"Time apna hai, Chhotu.\"",
                    "sfx": "Heavy footsteps, beat drop, SUV electronic unlock beep."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "Signature Punchline",
                    "scene": "Surprisingly, Sheru skips the fancy café, stops at a roadside tapri, picks up a glass cutting chai, clinks it with the old stall owner, and looks straight into camera with a smirk.",
                    "camera": "Medium close-up whip-pan to tapri, dramatic push-in on smirk, freeze frame.",
                    "prompt": "Cinematic medium close-up, Sheru Bhai at iconic Indian roadside tea stall holding glass cutting chai, smiling warmly at elderly vendor then turning toward camera with intense confident smirk, film grain.",
                    "dialogue": "Sheru: \"Mehngi gaadiyan shauk hain... par asli aukaat tapri ki chai mein milti hai.\"",
                    "sfx": "Glass clink, kettle whistle, sharp cinematic boom."
                },
            ],
        },
        {
            "ep": 2, "scen": 2, "title": "Chai Pe Charcha (The Deal Maker)",
            "logline": "Two rival dealers pull weapons at a godown; Sheru Bhai walks in unarmed and settles a crore-rupee deal in 30 seconds.",
            "bgm": "Tense ticking percussion (0–15s) → smooth confident orchestral swag (15–30s).",
            "hook": "\"Awaaz neechi, dimaag ooncha.\" (Ep 2/5)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "The Standoff",
                    "scene": "Dimly lit shipping godown. Two rival factions shout and aim flashlights at each other over metal crates. Metal shutters rattle as a lone silhouette steps through the fog.",
                    "camera": "Handheld shaky tension shots → snap cut to wide backlit silhouette at doorway.",
                    "prompt": "Dramatic wide shot inside dusty Indian warehouse, two rival groups arguing over crates, sudden backlit silhouette of Sheru Bhai standing in bright doorway fog, volumetric light beams, 9:16 cinema.",
                    "dialogue": "Rival: \"Kisne bulaya isko?!\" Chhotu (OS): \"Sheru Bhai ko bulaya nahi jaata...\"",
                    "sfx": "Metal clang, shouting muffled, heavy door slam echo."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "Calm Authority",
                    "scene": "Sheru calmly walks right between the raised weapons, pulls up a wooden crate, sits down, and pours steaming chai from a steel thermos into three glasses without flinching.",
                    "camera": "Smooth gimbal glide through tense crowd, close-up of steaming tea pouring.",
                    "prompt": "Medium shot, Sheru Bhai calmly sitting on wooden crate in middle of tense warehouse, pouring hot chai from steel thermos into small glasses, sunglasses reflecting warm bulb, unbothered expression.",
                    "dialogue": "Sheru: \"Goli chalane mein 1 second lagta hai... par dhandha 10 saal chalana ho toh chai peete hain.\"",
                    "sfx": "Liquid pouring, clock tick stops, dead silence."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "Deal Closed",
                    "scene": "Sheru slides a signed contract across the crate and flicks his brass lighter. Both rivals lower their hands and pick up the chai glasses. Sheru stands and exits.",
                    "camera": "Over-the-shoulder shot of contract slide → crisp close-up of brass lighter snap.",
                    "prompt": "Close-up of brass zippo lighter snapping shut in Sheru Bhai's hand with silver ring, blurred rivals nodding and picking up chai glasses in background, warm amber cinematic grade.",
                    "dialogue": "Sheru: \"50-50 deal. Kal subah 9 baje payment. Chai thandi mat karna.\"",
                    "sfx": "Lighter click, heavy bass thump, swagger outro chord."
                },
            ],
        },
        {
            "ep": 3, "scen": 3, "title": "Raat Ka Raja (Midnight Drive & Drip)",
            "logline": "When the city sleeps, Sheru Bhai's midnight lifestyle begins—speed, tailored style, and silent dominance.",
            "bgm": "Synthwave + desi dholki-trap hybrid, deep engine roar.",
            "hook": "\"Raat sabki hoti hai, par raaj sirf ek ka.\" (Ep 3/5)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "Engine Ignition",
                    "scene": "Underground concrete garage. Neon lights flicker on as Sheru's Chelsea boots step onto wet tarmac. Dashboard needles sweep red; headlights slice through darkness.",
                    "camera": "Macro shot of boots & key fob → dashboard sweep → front grille headlights flare.",
                    "prompt": "Macro cinematic shots, polished black Chelsea boots stepping on wet garage floor, matte black muscle SUV headlights turning on blindingly in dark underground parking, neon blue reflections.",
                    "dialogue": "Sheru (VO): \"Din mein log kaam dekhte hain... raat ko sirf style chalta hai.\"",
                    "sfx": "Deep V8 engine start, turbo spool, neon buzz."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "Neon Flyover & Club Entry",
                    "scene": "Aerial shot of the black SUV gliding across a sea-link / neon flyover. Cut to velvet-rope nightclub entrance—bouncers immediately unhook the rope before Sheru even slows down.",
                    "camera": "Drone tracking shot over bridge → whip-cut to Steadicam walk past velvet rope.",
                    "prompt": "Cinematic night drone shot of black SUV cruising on illuminated city sea-link bridge, transitioning to Sheru Bhai in velvet black jacket walking straight past bowing club bouncers, bokeh neon lights.",
                    "dialogue": "Bouncer: \"Evening, Sheru Bhai!\" (Sheru gives a two-finger salute without breaking stride.)",
                    "sfx": "Whoosh transition, muffled club bass opening up."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "VIP Terrace Toast",
                    "scene": "Sky-high club terrace overlooking city lights. Sheru raises a sparkling mocktail/espresso glass to the camera; fireworks/city bokeh glow behind him as he adjusts his collar.",
                    "camera": "Slow 180-degree arc shot around Sheru with city lights swirling behind.",
                    "prompt": "180-degree orbital shot around Sheru Bhai on luxury rooftop lounge terrace at night, holding crystal glass, city skyline bokeh lights glowing behind, confident half-smile, high-fashion cinema.",
                    "dialogue": "Sheru: \"Bheed mein chalna aasaan hai... akela chamakna seekho.\"",
                    "sfx": "Crystal clink, echoing bass drop, fade out."
                },
            ],
        },
        {
            "ep": 4, "scen": 4, "title": "Jaal Mein Sher (Cool Under Pressure)",
            "logline": "A greedy competitor traps Sheru Bhai in a locked parking deck with 10 men—only to learn who actually owns the building.",
            "bgm": "Low pulsing thriller synth (0–18s) → triumphant brass drop (18–30s).",
            "hook": "\"Shikaar karne aaye the, khud pinjre mein aa gaye.\" (Ep 4/5)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "The Ambush",
                    "scene": "Multi-level parking deck. Steel shutter crashes down behind Sheru. Ten men with hockey sticks step out from behind pillars; rival boss smirks from the hood of a car.",
                    "camera": "Wide symmetrical shot → fast rack focus from shutter to rival boss.",
                    "prompt": "Tense cinematic wide shot in concrete parking garage, steel shutter slamming shut, ten tough henchmen surrounding lone Sheru Bhai from all sides, cool fluorescent lighting, high contrast.",
                    "dialogue": "Rival Boss: \"Aaj tera lifestyle yahin khatam, Sheru!\"",
                    "sfx": "Shutter crash, metal bats tapping floor, tense riser."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "The Unbothered Check",
                    "scene": "Sheru doesn't flinch. He calmly checks his luxury analog wristwatch, taps his earpiece once, and lets out a small chuckle.",
                    "camera": "Tight close-up on wristwatch → slow zoom on Sheru's calm eyes behind sunglasses.",
                    "prompt": "Tight close-up on Sheru Bhai checking luxury silver wristwatch, then lifting chin with a calm amused smile, dark sunglasses reflecting surrounded goons, shallow depth of field.",
                    "dialogue": "Sheru: \"3... 2... 1... light band hone wali hai.\"",
                    "sfx": "Watch tick-tick-tick, subtle chuckle, power-down hum."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "Table Flip",
                    "scene": "All garage lights snap off—then emergency red lights turn on, revealing 20 of Sheru's men standing on the upper ramp! The rival drops his bat in shock as Sheru strolls out.",
                    "camera": "Dramatic tilt-up to upper ramp silhouette army → tracking shot as Sheru walks past stunned rival.",
                    "prompt": "Dramatic parking garage lit in crimson emergency lights, twenty suited bodyguards appearing on upper concrete ramp, rival boss frozen in shock as Sheru Bhai walks calmly toward exit.",
                    "dialogue": "Sheru: \"Jis building mein jaal bichhaya hai na... uske papers mere locker mein hain.\"",
                    "sfx": "Heavy breaker switch CLACK, orchestral brass hit, footsteps fading."
                },
            ],
        },
        {
            "ep": 5, "scen": 5, "title": "Dil Aur Dimaag (The Real King)",
            "logline": "True lifestyle isn't just cars and suits—Sheru Bhai shows why the whole city stands behind him.",
            "bgm": "Emotional piano + uplifting cinematic anthem build.",
            "hook": "\"Paisa sab khareed sakta hai, par duayein sirf kirdaar se milti hain.\" (Series 1 Finale)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "Street Injustice",
                    "scene": "Rainy evening market. Two arrogant goons shove an elderly flower-seller's cart, scattering marigolds in mud. People watch silently until a black umbrella blocks the goon's hand.",
                    "camera": "Low shot of scattered marigolds in puddle → tilt up to black umbrella & tailored sleeve.",
                    "prompt": "Cinematic rainy Indian street market, bright orange marigold flowers scattered in wet mud puddle, elderly vendor distressed, sudden black umbrella held by Sheru Bhai stepping in to shield vendor.",
                    "dialogue": "Goon: \"Aye hero, side hat!\" (Rain splashes; Sheru lowers umbrella slowly.)",
                    "sfx": "Cart crash, rain pouring, sudden music stop."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "Silent Justice & Kindness",
                    "scene": "Sheru stares coldly—the goons recognize him, apologize stammering, and pick up every flower themselves. Sheru hands the vendor a thick envelope and helps lift the cart.",
                    "camera": "Intense close-up of Sheru's stare → warm medium shot helping vendor.",
                    "prompt": "Sheru Bhai glaring intensely under streetlamp rain while bullies nervously pick up flowers, then Sheru gently handing cash envelope to smiling elderly flower vendor, warm golden streetlights.",
                    "dialogue": "Sheru: \"Is sheher mein kisi ki mehnat zameen par giri... toh samajhna Sheru ko bura laga.\"",
                    "sfx": "Thunder rumble, soft piano melody starts."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "King's Exit & Series Tease",
                    "scene": "Sheru walks back to his SUV as the whole street watches admiringly. Suddenly his phone buzzes with an unknown red icon notification—teasing Series 2 (*Dyna Ka Raaz*).",
                    "camera": "Heroic back-tracking shot → insert close-up of phone screen flashing 'DYNA'.",
                    "prompt": "Heroic rear tracking shot of Sheru Bhai walking through glowing wet street toward black SUV, quick insert shot of smartphone screen glowing red with cryptic text 'DYNA CALLING', cinematic cliffhanger.",
                    "dialogue": "Sheru (VO): \"Lifestyle khatam... ab khel shuru.\" (Phone chimes ominously.)",
                    "sfx": "Anthem swell, sudden eerie digital chime."
                },
            ],
        },
    ]

    for ep_data in lifestyle_eps:
        add_episode_block(
            doc,
            series_tag="Sheru Bhai Lifestyle",
            ep_num=ep_data["ep"],
            scenario_num=ep_data["scen"],
            title=ep_data["title"],
            logline=ep_data["logline"],
            bgm=ep_data["bgm"],
            hook=ep_data["hook"],
            clips=ep_data["clips"],
            accent_hex="14213D",
        )

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: SERIES 2 — DYNA KA RAAZ (EP 1–5)
    # =========================================================================
    add_heading_styled(doc, "4. Series 2: DYNA KA RAAZ (Episodes 1–5 | 30 Sec Each)", level=1, color_rgb=(120, 20, 40))

    dyna_eps = [
        {
            "ep": 1, "scen": 6, "title": "Laal Lifafa (The Red Envelope)",
            "logline": "A mysterious crimson envelope stamped with a gold 'D' lands on Sheru's desk—waking up a 5-year-old secret.",
            "bgm": "Eerie cello drone + distant thunder + heartbeat pulse.",
            "hook": "\"Kuch raaz dafan nahi hote... woh sahi waqt ka intezaar karte hain.\" (Ep 1/5)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "The Delivery",
                    "scene": "Midnight storm inside Sheru's dark study. Lightning flashes through venetian blinds, illuminating a blood-red envelope with a wax-sealed gold 'D' sitting on his glass desk.",
                    "camera": "Slow creepy dolly-in toward desk; lightning illuminates red envelope.",
                    "prompt": "Neo-noir dark study room at midnight, lightning flashing through window blinds onto glass desk holding a crimson envelope sealed with gold 'D' wax stamp, moody shadows, 9:16 thriller.",
                    "dialogue": "Chhotu (panicked): \"Bhai, security cameras 2 minute ke liye dead the... yeh kaun rakh gaya?\"",
                    "sfx": "Thunder crack, rain on glass, low cello hum."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "The Encrypted Chip",
                    "scene": "Sheru slices the seal with his pocket knife. Inside is a charred silver micro-chip and a single chess queen piece. He plugs the chip into his laptop—files begin auto-decrypting.",
                    "camera": "Macro shot of wax seal breaking & chess queen → over-shoulder laptop glow on Sheru's face.",
                    "prompt": "Macro shot of Sheru Bhai's hand cutting red wax seal revealing black chess queen and micro-chip, transitioning to blue laptop code reflecting on Sheru's shocked face in dark room.",
                    "dialogue": "Laptop AI Voice: \"File 09 Unlocked. Subject: DYNA.\"",
                    "sfx": "Paper slice, chess piece thud, rapid digital glitch beeps."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "The Warning",
                    "scene": "The screen flashes a red warning: 'SHERU, TUMNE ADHOORA SACH DEKHA THA — DYNA'. Sheru's jaw tightens as a sniper-red laser dot briefly flickers on the window glass and vanishes.",
                    "camera": "Extreme close-up of Sheru's eyes widening slightly → snap to window glass laser dot.",
                    "prompt": "Close-up of Sheru Bhai staring intently at glowing crimson laptop warning text, faint red laser dot flickering on rainy window behind him, intense neo-noir thriller atmosphere.",
                    "dialogue": "Sheru (whisper): \"Dyna... zinda hai?\"",
                    "sfx": "Heartbeat thump, sharp metallic sting, cut to black."
                },
            ],
        },
        {
            "ep": 2, "scen": 7, "title": "Purani Tasveer (Shadow From The Past)",
            "logline": "Sheru opens his hidden wall safe to investigate Dyna's trace—only to realize someone has been watching him for months.",
            "bgm": "Minimalist suspense synth + vinyl crackle + clockwork ticks.",
            "hook": "\"Dushman bahar nahi... purani yaadon ke andar chhupa tha.\" (Ep 2/5)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "The Secret Safe",
                    "scene": "Sheru slides aside a painting in his study and dials a brass safe. Inside lies an old 2019 group photo—half burnt—showing Sheru standing beside a blurred figure holding a 'D' pendant.",
                    "camera": "Close-up of safe dial spinning → macro reveal of half-burnt vintage photograph.",
                    "prompt": "Cinematic close-up of hands opening hidden steel wall safe, pulling out a half-burnt 2019 photograph showing young Sheru Bhai next to a mysterious person wearing a gold 'D' pendant, moody amber light.",
                    "dialogue": "Sheru (VO): \"2019 ki woh raat... jab sab jal gaya tha, mujhe laga kissa khatam.\"",
                    "sfx": "Safe clicks, paper rustle, faint fire memory echo."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "CCTV Breach",
                    "scene": "Chhotu pulls up recovered street CCTV footage on a tablet: across 5 different dates over the past year, a trench-coated figure in a silver fox-mask appears in the background of Sheru's life!",
                    "camera": "Fast montage cuts inside tablet screen zooming onto masked figure in crowds.",
                    "prompt": "Over-shoulder shot of tablet displaying grainy CCTV security footage frames, zooming in repeatedly on a mysterious figure in dark trench coat and silver fox-mask watching from across streets, thriller montage.",
                    "dialogue": "Chhotu: \"Bhai! Yeh pichle 6 mahine se har jagah aapke peeche tha!\"",
                    "sfx": "Camera shutter snaps, static hiss, rising suspense drone."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "Live Sighting",
                    "scene": "Lightning flashes outside the balcony. Across the street on a wet rooftop, the exact trench-coated figure stands holding an umbrella, raises two fingers in a salute, and steps backward into darkness.",
                    "camera": "Whip-pan from tablet to balcony → telephoto zoom through rain to opposite rooftop.",
                    "prompt": "Telephoto cinematic shot through pouring rain toward opposite building rooftop, mysterious trench-coated silhouette with silver fox-mask illuminated by lightning flash, raising hand then vanishing into fog.",
                    "dialogue": "Sheru: \"Gaadi nikaal, Chhotu. Aaj raaz khulega.\"",
                    "sfx": "Thunder boom, siren-like synth scream."
                },
            ],
        },
        {
            "ep": 3, "scen": 8, "title": "Baarish Mein Mulakaat (Rooftop Confrontation)",
            "logline": "In pouring rain on an abandoned mill rooftop, Sheru finally comes face-to-face with the masked Dyna.",
            "bgm": "Heavy cinematic drums + rainstorm roar + haunting flute/violin motif.",
            "hook": "\"Mask ke peeche chehra nahi... ek hisaab chhupa hai.\" (Ep 3/5)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "The Chase & Arrival",
                    "scene": "Sheru bursts through a rusted rooftop door into torrential rain. Neon billboards glow red and cyan below. At the edge of the roof stands Dyna, back turned, coat whipping in the wind.",
                    "camera": "Dynamic push-in as door kicks open → epic wide shot of two silhouettes on rainy rooftop.",
                    "prompt": "Epic wide 9:16 shot on rain-drenched Mumbai skyscraper rooftop at night, Sheru Bhai bursting through door, facing mysterious trench-coated Dyna standing near ledge, neon city glow in mist, cinematic.",
                    "dialogue": "Sheru: \"Bahut chhup-chhup khel liya! Kaun ho tum?!\"",
                    "sfx": "Door kick, howling wind, heavy rain."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "The Cryptic Face-Off",
                    "scene": "Dyna slowly turns. Raindrops bounce off the silver fox-mask. When Sheru steps forward ready to strike, Dyna effortlessly sidesteps, catches his wrist, and speaks in a distorted calm voice.",
                    "camera": "Slow-motion close-up turn → sharp kinetic close-up of wrist block in rain.",
                    "prompt": "Slow-motion close-up in heavy rain, masked figure Dyna in silver fox-mask turning under neon red light, smoothly blocking Sheru Bhai's wrist mid-move, water droplets frozen in air, action thriller.",
                    "dialogue": "Dyna (modulated): \"Goli chalane se pehle... Dockyard Vault 47 dekh lena, Sheru. Tumhara asli gaddar wahan milega.\"",
                    "sfx": "Rain slow-mo whoosh, cloth snap, modulated bass voice."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "The Brass Key Drop",
                    "scene": "Dyna tosses an old brass key onto the wet concrete and drops a smoke flare. Crimson smoke erupts; when it clears 2 seconds later, Dyna is gone—leaving only the spinning brass key.",
                    "camera": "Macro shot of key hitting puddle → crimson smoke blast → empty rooftop ledge.",
                    "prompt": "Brass key dropping into rainy rooftop puddle, sudden burst of thick crimson flare smoke engulfing frame, clearing to reveal empty ledge and Sheru Bhai picking up the key, neo-noir.",
                    "dialogue": "Sheru (staring at key): \"Vault 47... toh khel abhi shuru hua hai.\"",
                    "sfx": "Metallic key clink, flare hiss, dramatic bass slam."
                },
            ],
        },
        {
            "ep": 4, "scen": 9, "title": "Dockyard Vault (The Double Cross)",
            "logline": "Using Dyna's brass key, Sheru breaks into Vault 47—and discovers a shocking truth that shatters everything he believed.",
            "bgm": "Dark industrial thriller pulse + metallic echoes + sudden betrayal chord.",
            "hook": "\"Jisko dushman samjha, woh bacha raha tha... aur jo saath tha, wohi saanp nikla.\" (Ep 4/5)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "Unlocking Vault 47",
                    "scene": "Foggy harbour dockyard at 2 AM. Sheru inserts the brass key into rusted Vault 47. Heavy steel bolts slide open with screeching echoes; flashlight beam cuts into dusty darkness.",
                    "camera": "Low tracking walk through fog → tight close-up of brass key turning → vault door swinging.",
                    "prompt": "Moody foggy harbour dockyard at night, Sheru Bhai holding flashlight unlocking heavy rusted steel vault door marked '47' with brass key, dramatic beam of light cutting dark interior.",
                    "dialogue": "Sheru (VO): \"Paanch saal pehle isi dockyard mein mera sab kuch loota gaya tha...\"",
                    "sfx": "Foghorn distant, heavy lock crunch, creaking steel door."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "The Shocking Evidence",
                    "scene": "Inside lies a wall of old police dossiers, burned ledgers, and a hidden audio reel. Sheru hits play—a familiar voice confesses to framing Dyna and blaming Sheru's old mentor!",
                    "camera": "Flashlight panning across pinned evidence wall → tight close-up of spinning tape reel & Sheru's stunned face.",
                    "prompt": "Inside secret dark vault, flashlight illuminating wall of old crime photos and red strings, Sheru Bhai listening to vintage reel-to-reel tape player with stunned realization, dramatic chiaroscuro lighting.",
                    "dialogue": "Tape Voice: \"Sab ilzaam Dyna par daal do... Sheru kabhi sach nahi dhoond payega!\"",
                    "sfx": "Tape click, static hiss, shocking orchestral sting."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "The Ambush Trap",
                    "scene": "Suddenly the heavy vault door SLAMS shut from outside! Red armed-lock beacons flash. Outside the glass slit, an unexpected traitor's silhouette smirks and lights a match.",
                    "camera": "Whip-cut to slamming steel door → POV through small wired-glass slit showing traitor outside.",
                    "prompt": "Steel vault door slamming shut suddenly trapping Sheru Bhai inside, red alarm lights flashing, silhouette of shadowy traitor visible through small reinforced door window lighting a match, intense cliffhanger.",
                    "dialogue": "Traitor (OS): \"Sorry Sheru... Dyna ke saath tumhe bhi yahin dafan hona padega!\"",
                    "sfx": "BOOM door slam, alarm siren, match strike, black screen."
                },
            ],
        },
        {
            "ep": 5, "scen": 10, "title": "Aakhri Parda (The Final Reveal)",
            "logline": "Sheru escapes the vault trap and corners Dyna in the neon mirror hall—where the mask finally comes off.",
            "bgm": "High-octane action orchestra → sudden silence → emotional goosebump theme.",
            "hook": "\"Raaz khatam nahi hua... bas asli kahaani ab shuru hui hai!\" (Season Finale)",
            "clips": [
                {
                    "num": 1, "time": "00–10s", "beat": "The Breakout",
                    "scene": "Vault 47 fills with smoke—Sheru wraps his jacket, shoots/smashes the rusted ventilation grate, and rolls out onto the dock just as the vault explodes behind him in slow-mo.",
                    "camera": "Fast action handheld → epic slow-motion fireball exit behind Sheru.",
                    "prompt": "Action movie shot, Sheru Bhai diving out of exploding harbour warehouse dockyard vault in slow motion, orange fireball behind him, dark jacket dusty, sparks flying, 9:16 blockbuster cinema.",
                    "dialogue": "Sheru (VO): \"Aag se khelne ki galti... sabne ek hi baar ki hai.\"",
                    "sfx": "Glass shatter, massive explosion boom, ringing ears."
                },
                {
                    "num": 2, "time": "10–20s", "beat": "Unmasking Dyna",
                    "scene": "Inside an abandoned neon-lit glass factory, Sheru points his weapon at Dyna. Dyna doesn't run—slowly reaches up, unhooks the silver fox-mask, and lets it drop. It's Sheru's presumed-dead partner/sister-in-arms **Devika ('Dyna')**!",
                    "camera": "Slow dolly-in across shattered mirrors → dramatic close-up as mask falls in slow motion.",
                    "prompt": "Dramatic neon-lit abandoned glass hall, Sheru Bhai aiming ahead while masked Dyna slowly removes silver fox-mask revealing a fierce, scarred-cheek Indian woman (Devika) with intense emotional eyes, mask falling in slow motion.",
                    "dialogue": "Sheru (stunned): \"Devika...?!\" Dyna: \"Naam badal liya tha, Sheru... kyunki sach zinda rakhna tha.\"",
                    "sfx": "Music cuts dead, mask clattering on glass floor, sharp violin note."
                },
                {
                    "num": 3, "time": "20–30s", "beat": "The Unbreakable Alliance",
                    "scene": "Footsteps echo—the traitor's armed convoy surrounds the glass hall. Sheru lowers his weapon, stands shoulder-to-shoulder with Dyna, and slips his amber aviators back on. Both cock weapons simultaneously.",
                    "camera": "Heroic low-angle two-shot rotating around Sheru & Dyna back-to-back, headlights flooding in.",
                    "prompt": "Heroic low-angle rotating shot of Sheru Bhai and unmasked Dyna standing back-to-back in shattered neon glass hall as rival headlights flood through windows, Sheru adjusting sunglasses, blockbuster finale.",
                    "dialogue": "Dyna: \"Ab bhi mere saath hai?\" Sheru (smirking): \"Sher akela ho ya do... shikaar toh hoga. Season 2 soon!\"",
                    "sfx": "Twin weapon clicks, massive bass-drop anthem, 'TO BE CONTINUED' slam."
                },
            ],
        },
    ]

    for ep_data in dyna_eps:
        add_episode_block(
            doc,
            series_tag="Dyna Ka Raaz",
            ep_num=ep_data["ep"],
            scenario_num=ep_data["scen"],
            title=ep_data["title"],
            logline=ep_data["logline"],
            bgm=ep_data["bgm"],
            hook=ep_data["hook"],
            clips=ep_data["clips"],
            accent_hex="781428",
        )

    # Section 5: AI Video Automation Pipeline Guide
    add_heading_styled(doc, "5. AI Video Automation Workflow (10s Clip -> 30s Movie Episode)", level=1)
    add_callout_box(
        doc,
        "Recommended Automated Assembly Pipeline for All 10 Episodes",
        [
            "1. Character Lock First: Generate 1 master reference image for Sheru Bhai and 1 for Dyna (unmasked + masked). Pass the reference image to every 10-second video generation prompt so faces and outfits stay 100% consistent across all 30 clips.",
            "2. 10-Second Clip Generation: Run each clip prompt (Clip 1, Clip 2, Clip 3) at 10s duration (or two 5s chained shots with last-frame-to-first-frame continuity) in Kling / Runway / Veo / Sora.",
            "3. Voiceover & Lip-Sync / Narration: Generate Hinglish dialogues using ElevenLabs (deep baritone for Sheru, calm modulated female/mystery voice for Dyna) timed strictly inside 8.5s per clip so 1.5s stays clean for breathing room & transitions.",
            "4. Auto-Stitch & Movie Grade: Concatenate Clip 1 (0-10s) + Clip 2 (10-20s) + Clip 3 (20-30s) via FFmpeg/CapCut template with 0.3s cinematic whoosh/crossfade, add subtle 2.39:1 letterbox bars (optional for movie feel), auto-burn bold Hindi/Hinglish subtitles, and export 30-second episodes.",
        ],
        bg_hex="EFF6FF",
        border_hex="1D4ED8",
    )

    doc.save(OUTPUT_FILE)
    print(f"Successfully generated: {OUTPUT_FILE}")


if __name__ == "__main__":
    build_document()
