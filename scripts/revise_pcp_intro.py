"""Apply English wording revisions to the PCP introduction deck.

Usage: python3 revise_pcp_intro.py <input.pptx> <output.pptx>

Each edit is keyed by (slide number, prefix of the original paragraph text).
The paragraph keeps the formatting of its longest run; line breaks in the
new text become <a:br/>.
"""
import copy
import sys

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.text.text import _Paragraph

PARA_EDITS = {
    # Slide 2: Executive Summary
    (2, "This business aims to establish"): (
        "We aim to build plants that turn unused oil, a by-product of vegetable oil production, "
        "into biofuel and high-value products. The plants combine Phytochem Products' high-yield, "
        "energy-saving ion-exchange resin process with YOKOGAWA's measurement, control and modeling "
        "technologies. Vegetable oil manufacturers gain a new revenue stream while reducing their "
        "environmental impact (less waste, carbon-neutral fuel)."
    ),
    (2, "The target market is vegetable oil"): (
        "Our target customers are vegetable oil manufacturers in Japan and overseas, mainly in "
        "Malaysia and Indonesia. Oil production always generates unused oil, at several percent or "
        "more of output, so a plant built next to an oil mill has a stable feedstock supply."
    ),
    (2, "On top of the strong economics"): (
        "Beyond the strong economics of the process itself, our optimization package (spectroscopic "
        "analysis + physical models + process control) raises yield, maximizes throughput and "
        "stabilizes operation. In addition to existing products such as DCS, YOKOGAWA aims to earn "
        "recurring revenue from this package."
    ),
    # Slide 3: Business Overview and Business Model
    (3, "We combine our partner's process"): (
        "We combine our partner's process technology with YOKOGAWA's technology and know-how to "
        "deliver profitable, low-impact plants to customers, mainly vegetable oil manufacturers"
    ),
    (3, "✓A business providing plants"): (
        "✓We provide plants that process unused resources by combining YOKOGAWA's measurement, "
        "control and data analytics with Phytochem Products' (PCP) ion-exchange resin method "
        "(ambient temperature and pressure, energy-saving, high-yield)"
    ),
    (3, "✓The plant separates and recovers"): (
        "✓The plant separates and recovers biofuel and high-value components (e.g., tocotrienols, "
        "known as \"super vitamin E\") from fatty acid oil and scum oil, by-products of vegetable "
        "oil production"
    ),
    (3, "✓Main customers are vegetable oil makers"): (
        "✓Our main customers, vegetable oil manufacturers, turn unused resources into biofuel and "
        "high-value products, gaining a new revenue stream and reducing their environmental impact "
        "(less waste, carbon-neutral fuel)"
    ),
    (3, "✓YOKOGAWA earns revenue"): (
        "✓YOKOGAWA earns revenue from existing products and services such as DCS and control "
        "engineering, as well as from a measurement, modeling and control package developed "
        "specifically for this plant"
    ),
    # Slide 4: Partner overview
    (4, "A Tohoku University startup with process"): (
        "A Tohoku University startup whose process technology turns unused oil (a by-product of "
        "vegetable oil production) into biofuel and high-value products. The process is high-yield "
        "and energy-saving, but complex to control"
    ),
    (4, "・A Tohoku University startup established"): (
        "・Spun out of Tohoku University to commercialize research from Prof. Kitakawa's laboratory"
    ),
    (4, "・Develops technology to extract"): (
        "・Develops technology to recover valuable resources from by-products of vegetable oil "
        "production"
    ),
    (4, "Formerly in plant design"): "Former plant designer at Tsukishima Kikai",
    (4, "Strengths: Highly economical"): "Strength: Excellent economics",
    (4, "Feedstock is processed at ambient"): (
        "Feedstock is processed at ambient temperature and pressure. Compared with conventional "
        "vacuum distillation, the process uses 1/10 or less of the energy and recovers 1.6x or more "
        "high-value products"
    ),
    (4, "Weaknesses: Complex process control"): "Challenge: Complex process control",
    (4, "Three batch processes"): (
        "Three batch processes with different functions run in parallel, so the start/end timing "
        "of each batch must be adjusted and the whole process kept in sync"
    ),
    # Slide 5: Target market
    (5, "Target market: vegetable oil"): (
        "We target vegetable oil manufacturers. Our feedstock is unused oil, generated at several "
        "percent or more of oil output. Target countries include Japan, Malaysia, Indonesia, "
        "Thailand, Canada, India and China"
    ),
    (5, "Main customer candidates, oils handled"): (
        "Key customer candidates, oils handled / oil production volume *3"
    ),
    (5, "Integrated / major oil & fat makers"): "Major oil & fat makers",
    (5, "Thailan (rice bran oil)"): "Thailand (rice bran oil)",
    (5, "✓Jaikao Corporation"): "✓Jaikao Corporation Co., Ltd., and others",
    (5, "Canada (Canola)"): "Canada (canola)",
    (5, "✓Bunge"): "✓Bunge",
    (5, "✓Cargill and others"): "✓Cargill, and others",
    (5, "*Oil production volume to be investigated"): "*Production volumes to be confirmed",
    (5, "FY2030 estimated size"): "Estimated size, FY2030 *1",
    (5, "✓The plant is built next to"): (
        "✓The plant is built next to the oil mill as an add-on facility"
    ),
    (5, "✓Stable feedstock supply"): "✓Ensures a stable feedstock supply",
    # Slide 6: Schedule
    (6, "The collaboration has three main phases"): (
        "The collaboration has three phases, and we are now in Phase 2 (pilot-scale technology "
        "demonstration)."
    ),
    (6, "A commercial plant involving biofuel users"): (
        "We are planning the first commercial plant with biofuel users, targeting start-up in FY28"
    ),
    (6, "Phase1"): "Phase 1",
    (6, "2023/7-2024/8"): "Jul 2023 – Aug 2024",
    (6, "Phase2"): "Phase 2",
    (6, "2024/9-2027/8"): "Sep 2024 – Aug 2027",
    (6, "Phase3"): "Phase 3",
    (6, "2027/9"): "Sep 2027 –",
    (6, "・Mother plant"): "・Reference plant",
    (6, "✓Study of physical model building"): "✓Study of physical modeling (mainly data analysis)",
    (6, "✓Study process optimization by control"): "✓Study control-based optimization",
    (6, "Now: technology demo at the pilot plant"): (
        "Current status: pilot plant demonstration underway (since Jul 2025)"
    ),
    (6, "■Commercial Plant No.1"): "■Commercial Plant No. 1 (biofuel): start-up planned for FY28",
    (6, "- Feedstock (fatty acid oil) supply"): "- Supplies feedstock (fatty acid oil)",
    (6, "- Biodiesel use"): "- Uses biodiesel",
    (6, "Cumulative order target (FY30)"): "Cumulative order target by FY30:",
    (6, "¥2.0–2.5 bn"): "¥2.0–2.5 bn (Japan + overseas)",
    # Slide 7: NEDO program
    (7, "The program consists of 1."): (
        "The program has four stages: 1. Feasibility Study (FS), 2. FEED, 3. Demonstration and "
        "4. Follow-up."
    ),
    (7, "We are applying for 1. FS"): (
        "We are applying for the FS to select a demo site, evaluate the economics and draft a plan "
        "for moving on to FEED and Demonstration."
    ),
    (7, "Output of 1."): "Feasibility Study output = application for FEED",
    (7, "Application guidelines (from NEDO"): "Requirements (from NEDO's implementation guidelines)",
    (7, "✓ Local needs are understood"): (
        "✓ Local needs are identified and a technology to meet them is proposed."
    ),
    (7, "✓ An implementation structure"): (
        "✓ An implementation structure with the partner country is established and a funding plan "
        "is prepared."
    ),
    (7, "✓ A business model based on market"): (
        "✓ A business model is developed based on market and competitor analysis, and its economic "
        "advantages at deployment are quantified."
    ),
    (7, "• Demo site selection & support letter"): "• Demo site selection & letter of support",
    (7, "Entrusted project"): "Commissioned project",
    (7, "*If desired"): "*Optional",
    # Slide 8: FS survey plan
    (8, "The FS narrows down candidate"): (
        "The FS will narrow down candidate countries/companies and prepare plans for NEDO FEED "
        "and Demonstration."
    ),
    (8, "Define demo company, site"): (
        "Define demo company, site, feedstock and basic conditions → in principle, select one "
        "company/site"
    ),
    (8, "Complete demo & business plans"): (
        "Complete demo & business plans for the NEDO Demonstration stage → ready for a Go/No-Go "
        "decision"
    ),
    # Slide 9: Proposed actions
    (9, "1. Contact / online pre-consultation"): "1. Initial contact / online meetings with candidates",
    (9, "・Identify and select candidates"): (
        "・Identify and select candidates (with Showa Sangyo, PCP, YOKOGAWA)"
    ),
    (9, "・Confirm customer interest"): "・Confirm candidates' interest via online meetings",
    (9, "・Introduce technology & understand"): (
        "・Visit sites to introduce our technology and understand local needs (with Showa Sangyo, "
        "PCP, YOKOGAWA)"
    ),
    (9, "・Site visits w/"): None,
    (9, "・Local regulatory survey by Yokogawa"): "・Local regulatory survey (YOKOGAWA)",
    (9, "・Start local regulatory survey"): "・Start the local regulatory survey",
    (9, "・Detailed survey of the demo partner"): (
        "・Detailed survey of the demo partner's site (by YJP plant engineers)"
    ),
    (9, "・Support for local regulatory"): "・Support with local regulatory compliance",
    (9, "・Local support during visits"): "・On-site support during visits to local companies",
    (9, "4. MOU consideration"): "4. MOU discussions",
    (9, "・Draft and sign MOU"): "・Draft and sign an MOU",
    (9, "Overview"): "Step",
    # Slides 10-12: Candidate lists
    (10, "Could we introduce our technology"): (
        "Could you help us introduce our technology to the companies below and gauge their "
        "interest?"
    ),
    (10, "Are there any other companies"): (
        "Please also let us know if there are other companies we should contact."
    ),
    (11, "Could we introduce our technology"): (
        "Could you help us introduce our technology to the companies below and gauge their "
        "interest?"
    ),
    (11, "Are there any other companies"): (
        "Please also let us know if there are other companies we should contact."
    ),
    (12, "Could we introduce our technology"): (
        "Could you help us introduce our technology to the companies below and gauge their "
        "interest?"
    ),
    (12, "Are there any other companies"): (
        "Please also let us know if there are other companies we should contact."
    ),
    (10, "Louis Lee Sze Koon, PhD"): (
        "Louis Lee Sze Koon, PhD (Manager, Synthesis & Process and Specialty Applications)"
    ),
    (10, "Research and Development Centre"): (
        "Research and Development Centre, KL-Kepong Oleomas Sdn. Bhd. (Klang, Selangor, Malaysia)"
    ),
    (10, "PCP has a contact with"): "PCP is in contact with Dr. Louis Lee Sze Koon at KLK.",
    (10, "Darrell-san, please advise if YEM has other"): (
        "Darrell-san, please let us know if YEM has any other contacts at KLK."
    ),
    (10, "Darrell-san, please advise if YEM has a contact"): (
        "Darrell-san, please let us know if YEM has a contact at this company."
    ),
    (10, "Sinar mas"): "Sinar Mas (Tokuyama Kogyo)",
    (10, "Fuji Oil (ITOCHU)"): "Fuji Oil (ITOCHU)",
    (11, "King Rice Oil Group"): "King Rice Oil Group (Thai Edible Oil / Thai Ruam Jai Vegetable Oil)",
    (11, "Please advise if YTH"): "Please let us know if YTH has a contact at this company.",
    (11, "Jaikao Corporation"): "Jaikao Corporation Co., Ltd.",
    (11, "LPP RICE BRAN OIL"): "LPP Rice Bran Oil Co., Ltd.",
    (12, "Edmonton Global"): "Edmonton Global",
    (12, "PCP met with Brent Jensen"): (
        "PCP met with Brent Jensen, Vice President, who offered to introduce us to crushers, "
        "logistics companies and other partners as needed."
    ),
    (12, "Canola (rapeseed)"): "Canola (rapeseed)",
    (12, "Cargill (Japan)"): "Cargill (Japan)",
}

# Paragraphs containing hyperlinks: only the listed run is rewritten.
RUN_EDITS = {
    (2, "Joint development with ", 2): (
        " began in 2023. We are now in Phase 2, demonstrating the technology at a pilot plant and "
        "developing the optimization package. We are working with end users toward "
        "commercialization, targeting start-up of the first commercial plant in FY28."
    ),
}


def text_frames(shapes):
    for shape in shapes:
        if shape.shape_type == 6:
            yield from text_frames(shape.shapes)
            continue
        if shape.has_text_frame:
            yield shape.text_frame
        if getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


def normalized(text):
    return text.replace("’", "'").replace("（", "(").replace("）", ")").strip()


def set_paragraph_lines(para, lines):
    """Write each line as its own paragraph, cloning the paragraph properties."""
    p = para._p
    set_paragraph_text(para, lines[0])
    prev = p
    for line in lines[1:]:
        new_p = copy.deepcopy(p)
        prev.addnext(new_p)
        prev = new_p
        set_paragraph_text(_Paragraph(new_p, para._parent), line)


def set_paragraph_text(para, new_text):
    p = para._p
    runs = p.findall(qn("a:r"))
    if any(r.find(qn("a:rPr")) is not None and r.find(qn("a:rPr")).find(qn("a:hlinkClick")) is not None
           for r in runs):
        raise ValueError(f"hyperlink in paragraph: {para.text!r}")
    template = max(runs, key=lambda r: len(r.findtext(qn("a:t")) or ""))
    rpr = template.find(qn("a:rPr"))
    for child in list(p):
        if child.tag in (qn("a:r"), qn("a:br"), qn("a:fld")):
            p.remove(child)
    end = p.find(qn("a:endParaRPr"))
    for i, line in enumerate(new_text.split("\n")):
        if i:
            br = p.makeelement(qn("a:br"), {})
            if rpr is not None:
                br.append(copy.deepcopy(rpr))
            _insert(p, br, end)
        r = p.makeelement(qn("a:r"), {})
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        t = r.makeelement(qn("a:t"), {})
        t.text = line
        r.append(t)
        _insert(p, r, end)


def _insert(p, el, end):
    if end is not None:
        end.addprevious(el)
    else:
        p.append(el)


def main(src, dst):
    prs = Presentation(src)
    used = {k: 0 for k in PARA_EDITS}
    used_runs = {k: 0 for k in RUN_EDITS}
    for idx, slide in enumerate(prs.slides, 1):
        for tf in text_frames(slide.shapes):
            for para in tf.paragraphs:
                full = para.text
                for (s, prefix, run_idx), new in RUN_EDITS.items():
                    if s == idx and full.startswith(prefix):
                        para.runs[run_idx].text = new
                        used_runs[(s, prefix, run_idx)] += 1
                # Lines may be separated by <a:br/> (\v) or by a literal newline in run text.
                lines = full.replace("\v", "\n").split("\n")
                out, changed = [], False
                for line in lines:
                    text = normalized(line)
                    matches = [k for k in PARA_EDITS
                               if k[0] == idx and text and text.startswith(normalized(k[1]))]
                    if not matches:
                        out.append(line)
                        continue
                    key = max(matches, key=lambda k: len(k[1]))
                    used[key] += 1
                    changed = True
                    if PARA_EDITS[key] is not None:
                        out.append(PARA_EDITS[key])
                if not changed:
                    continue
                if "\v" in full:
                    set_paragraph_text(para, "\n".join(out))
                else:
                    set_paragraph_lines(para, out)
    missing = [k for k, n in {**used, **used_runs}.items() if n == 0]
    if missing:
        raise SystemExit(f"unmatched edits: {missing}")
    prs.save(dst)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
