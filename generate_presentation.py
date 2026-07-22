import sys
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# Initialize presentation
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Color Scheme
NAVY = RGBColor(10, 25, 47)        # Primary background for Dark slides, primary theme color
GOLD = RGBColor(212, 175, 55)      # Accent color (Gwalior Police style gold)
WHITE = RGBColor(255, 255, 255)    # Light text / Background for light elements
LIGHT_BG = RGBColor(245, 247, 250)  # Main slide background (light gray/off-white)
CHARCOAL = RGBColor(33, 37, 41)     # Main body text color on light slides
CRIMSON = RGBColor(190, 30, 45)    # Warning / Flagged highlight red
DUSTY_BLUE = RGBColor(100, 120, 145) # Secondary headers / details
BORDER_GRAY = RGBColor(218, 224, 233) # Default card border

# Font Names
HEADER_FONT = "Trebuchet MS"
BODY_FONT = "Arial"

def set_slide_background(slide, color):
    """Sets a solid color background for the slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_header_and_footer(slide, title_text):
    """Adds a standard header, divider line, and footer to a content slide."""
    # Main Slide Title
    title_box = slide.shapes.add_textbox(Inches(0.75), Inches(0.5), Inches(11.833), Inches(0.8))
    tf = title_box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.name = HEADER_FONT
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = NAVY
    
    # Top Thin Divider Line
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(1.3), Inches(11.833), Inches(0.03))
    shape.fill.solid()
    shape.fill.fore_color.rgb = GOLD
    shape.line.fill.background() # invisible line border
    
    # Footer Box
    footer_box = slide.shapes.add_textbox(Inches(0.75), Inches(6.95), Inches(11.833), Inches(0.3))
    tf_f = footer_box.text_frame
    tf_f.margin_left = tf_f.margin_top = tf_f.margin_right = tf_f.margin_bottom = 0
    p_f = tf_f.paragraphs[0]
    p_f.text = "NARCOSCOPE AI  |  Gwalior Police Hackathon 2026  |  Cybersecurity Cell Showcase"
    p_f.alignment = PP_ALIGN.LEFT
    p_f.font.name = BODY_FONT
    p_f.font.size = Pt(9.5)
    p_f.font.color.rgb = DUSTY_BLUE
    p_f.font.bold = True

def add_bullet_points(tf, bullets, bullet_size=13, space_after=8, body_color=CHARCOAL, bold_lead_color=NAVY):
    """Formats bullet points with bold lead-ins."""
    for i, bullet in enumerate(bullets):
        if i == 0 and len(tf.paragraphs[0].text) == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
            
        p.space_after = Pt(space_after)
        p.level = 0
        
        # Split on the first colon to create a bold lead-in
        if ":" in bullet:
            lead_in, main_text = bullet.split(":", 1)
            
            run_lead = p.add_run()
            run_lead.text = lead_in + ":"
            run_lead.font.name = BODY_FONT
            run_lead.font.size = Pt(bullet_size)
            run_lead.font.bold = True
            run_lead.font.color.rgb = bold_lead_color
            
            run_text = p.add_run()
            run_text.text = main_text
            run_text.font.name = BODY_FONT
            run_text.font.size = Pt(bullet_size)
            run_text.font.color.rgb = body_color
        else:
            run = p.add_run()
            run.text = bullet
            run.font.name = BODY_FONT
            run.font.size = Pt(bullet_size)
            run.font.color.rgb = body_color

def add_card(slide, left, top, width, height, border_color, fill_color=WHITE):
    """Draws a card background with rounded corners."""
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.5)
    else:
        shape.line.fill.background()
    return shape

def add_card_text(slide, left, top, width, height, title, bullets, title_color=NAVY, body_color=CHARCOAL, bullet_size=13, space_after=8, bold_lead_color=NAVY):
    """Adds a text frame centered on the card with a title and bullet points."""
    tb = slide.shapes.add_textbox(left + Inches(0.2), top + Inches(0.2), width - Inches(0.4), height - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    
    # Title
    if title:
        p = tf.paragraphs[0]
        p.text = title
        p.font.name = HEADER_FONT
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = title_color
        p.space_after = Pt(10)
    
    # Bullets
    add_bullet_points(tf, bullets, bullet_size, space_after, body_color, bold_lead_color)

def draw_arrow(slide, left, top, width, height, color=GOLD):
    """Draws a gold transition arrow between cards."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()

# ==============================================================================
# SLIDE BUILDERS
# ==============================================================================

def create_title_slide(prs):
    """Slide 1: Dark Title Slide (Wow factor)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, NAVY)
    
    # Gold decorative top bar
    accent_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.2))
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = GOLD
    accent_bar.line.fill.background()
    
    # Gold vertical stripe on left
    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.5), Inches(0.08), Inches(4.5))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = GOLD
    stripe.line.fill.background()
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.9), Inches(1.8), Inches(11.5), Inches(1.4))
    tf = title_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "NARCOSCOPE AI"
    p.font.name = HEADER_FONT
    p.font.size = Pt(60)
    p.font.bold = True
    p.font.color.rgb = GOLD
    
    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(0.9), Inches(3.1), Inches(11.5), Inches(1.0))
    tf_sub = subtitle_box.text_frame
    tf_sub.word_wrap = True
    p_sub = tf_sub.paragraphs[0]
    p_sub.text = "Cross-Platform Intelligence Platform for Digital Narcotics Trade"
    p_sub.font.name = BODY_FONT
    p_sub.font.size = Pt(22)
    p_sub.font.color.rgb = WHITE
    
    # Right decorative "badge/emblem" card placeholder
    add_card(slide, Inches(9.0), Inches(2.2), Inches(3.5), Inches(3.2), GOLD, NAVY)
    badge_box = slide.shapes.add_textbox(Inches(9.1), Inches(2.5), Inches(3.3), Inches(2.6))
    tf_b = badge_box.text_frame
    tf_b.word_wrap = True
    
    p_b1 = tf_b.paragraphs[0]
    p_b1.text = "GWALIOR POLICE\nCYBERSECURITY CELL"
    p_b1.alignment = PP_ALIGN.CENTER
    p_b1.font.name = HEADER_FONT
    p_b1.font.size = Pt(18)
    p_b1.font.bold = True
    p_b1.font.color.rgb = GOLD
    
    p_b2 = tf_b.add_paragraph()
    p_b2.text = "\nTACTICAL DEMO\nHACKATHON 2026"
    p_b2.alignment = PP_ALIGN.CENTER
    p_b2.font.name = BODY_FONT
    p_b2.font.size = Pt(14)
    p_b2.font.color.rgb = WHITE
    p_b2.font.bold = True

    # Metadata
    meta_box = slide.shapes.add_textbox(Inches(0.9), Inches(4.7), Inches(7.5), Inches(1.5))
    tf_meta = meta_box.text_frame
    tf_meta.word_wrap = True
    
    details = [
        "Focus: Automated Surveillance, UPI Entity Resolution & Admissible Evidence Dossiers",
        "Framework compliance: Section 63 BSA (Admissibility) & Section 91 BNSS (Requisitions)"
    ]
    for detail in details:
        p_m = tf_meta.add_paragraph()
        p_m.text = detail
        p_m.space_after = Pt(4)
        p_m.font.name = BODY_FONT
        p_m.font.size = Pt(14)
        p_m.font.color.rgb = RGBColor(170, 185, 205)

def create_threat_slide(prs):
    """Slide 2: The Threat & Operational Pain Points (Light, 2 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "1. The Threat: Social Media Narcotics Epidemic")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(5.6)
    
    # Left Column: The Problem (Crimson Border)
    add_card(slide, Inches(0.75), col_y, col_w, col_h, CRIMSON, WHITE)
    bullets_l = [
        "Direct-to-Youth Distribution: Cartels exploit Telegram public channels/groups, WhatsApp groups, and Instagram bios to market drug stock lists directly to students.",
        "Automated Cartel Storefronts: Dealers use interactive Telegram bots that handle stock catalogs, automated menus, and instant delivery commands.",
        "Dynamic Infrastructure: Pre-announcing backup channel links and private groups so the dealer's community survives platform bans.",
        "Local Slang & Codes: Extensive use of Romanized Hindi (Hinglish) and coded emojis (🔌, 💊, ❄️, 🌿) that traditional keyword blockers miss."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "The Social Media Threat", bullets_l, title_color=CRIMSON, bullet_size=14, space_after=12)
    
    # Right Column: Police Bottlenecks (Crimson Border)
    add_card(slide, Inches(6.983), col_y, col_w, col_h, CRIMSON, WHITE)
    bullets_r = [
        "Fragmented & Manual Monitoring: Cyber cells must manually browse profiles and screenshot chats, which is slow and impossible to scale.",
        "Isolated Identities: Cannot easily connect accounts across platforms (e.g. linking a Telegram bot seller and an Instagram advertiser).",
        "Unicode Filter Bypass: Dealers insert stylized letters (𝐌𝐃𝐌𝐀), character spacing (m d m a), or zero-width gaps to bypass regex blocks.",
        "Admissibility Challenges: Raw screenshots lack hash validations and legal certifications, making them easy to challenge in court."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "Surveillance Pain Points", bullets_r, title_color=CRIMSON, bullet_size=14, space_after=12)

def create_evasion_slide(prs):
    """Slide 3: Technical Evasion Tactics (Light, 3 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "2. Evasion Tactics: Slang, Unicode & Emoji")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(3.68)
    
    # Col 1: Unicode Manipulation
    add_card(slide, Inches(0.75), col_y, col_w, col_h, CRIMSON, WHITE)
    bullets_1 = [
        "Stylized Characters: Using math bold (e.g. 𝐌𝐃𝐌𝐀, 𝐋𝐒𝐃) or italics to cheat filters.",
        "Letter Spacing: Inserting spaces (m d m a, w e e d) to break basic regex word splits.",
        "Invisible Characters: Inserting zero-width spaces or non-joiners to divide words programmatically while remaining visible to humans."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "Unicode & Spacing Tricks", bullets_1, title_color=CRIMSON, bullet_size=13, space_after=14)
    
    # Col 2: Bilingual Slang
    add_card(slide, Inches(4.83), col_y, col_w, col_h, CRIMSON, WHITE)
    bullets_2 = [
        "Hinglish Blend: Romanized Hindi ('maal delivery ready', 'dm to order') evades standard English-trained models.",
        "Local Dialects: Using regional slang (afeem, chitta, garda, chitte ka maal) in both Latin and Devanagari (चिट्टा, गांजा).",
        "Abbreviation Shifts: Rapidly changing nicknames to refer to substances (meow meow, molly, blotter)."
    ]
    add_card_text(slide, Inches(4.83), col_y, col_w, col_h, "Bilingual Language Evasion", bullets_2, title_color=CRIMSON, bullet_size=13, space_after=14)
    
    # Col 3: Emoji Codes
    add_card(slide, Inches(8.91), col_y, col_w, col_h, CRIMSON, WHITE)
    bullets_3 = [
        "Visual Codes: Emojis represent products (💊 pills, ❄️ cocaine, 🌿 weed, 🍬 mdma/molly).",
        "Dealer Roles: Emojis describe functions (🔌 'the plug'/dealer, 🚀 fast delivery).",
        "Context Evasion: Disguising sales posts as normal chat by surrounding drug offers with high-density emojis to fool classifiers."
    ]
    add_card_text(slide, Inches(8.91), col_y, col_w, col_h, "Emoji Signal Coding", bullets_3, title_color=CRIMSON, bullet_size=13, space_after=14)

def create_solution_overview_slide(prs):
    """Slide 4: Solution: NarcoScope AI Platform (Light, 2 Columns - Problem vs Solution comparison)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "3. Solution: NarcoScope AI Platform")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(5.6)
    
    # Left Column: Manual Surveillance (Charcoal fill, red border)
    add_card(slide, Inches(0.75), col_y, col_w, col_h, CRIMSON, RGBColor(250, 230, 230))
    bullets_l = [
        "Slow Manual Surveillance: Triage depends on manual scrolling and copy-pasting of chats.",
        "Slang & Obfuscation Blindspot: Misses Hinglish, zero-width gaps, and stylized unicode fonts.",
        "Isolated Investigation Context: Accounts on Telegram and Instagram are treated as separate, unlinked entities.",
        "Weak Legal Stand: Captured screenshots are easily disputed without cryptographic hash custody."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "Manual Surveillance (Traditional)", bullets_l, title_color=CRIMSON, body_color=CHARCOAL, bullet_size=14, space_after=16, bold_lead_color=CRIMSON)
    
    # Right Column: NarcoScope AI (Navy fill, gold border, white text!)
    add_card(slide, Inches(6.983), col_y, col_w, col_h, GOLD, NAVY)
    bullets_r = [
        "Automated Live Scans: Continuous Telegram monitoring with automatic risk triage alerts.",
        "Evasion-Resistant Preprocessing: NFKC normalization and spacing/leetspeak de-obfuscation.",
        "UPI Network Resolution: Cross-platform entity resolution linking storefronts sharing the same UPI ID.",
        "Court-Admissible Dossier: Server-side SHA-256 evidence hashing and Section 63 BSA forms."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "NarcoScope AI (Automated & Legal)", bullets_r, title_color=GOLD, body_color=WHITE, bullet_size=14, space_after=16, bold_lead_color=GOLD)

def create_workflow_slide(prs):
    """Slide 5: Workflow: End-to-End Processing Architecture (Light, 4 columns + 3 arrows)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "4. Workflow: End-to-End Ingestion & Processing")
    
    col_y = Inches(1.8)
    col_h = Inches(4.7)
    col_w = Inches(2.72)
    
    # Column 1: Ingestion
    add_card(slide, Inches(0.75), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_1 = [
        "Live Scrapers: official Telegram MTProto API client (Telethon).",
        "Forensics Import: WhatsApp export files and Instagram bio JSONs."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "1. INGESTION", bullets_1, title_color=NAVY, bullet_size=13, space_after=12)
    
    # Arrow 1
    draw_arrow(slide, Inches(3.51), Inches(3.8), Inches(0.17), Inches(0.15), GOLD)
    
    # Column 2: Preprocessing
    add_card(slide, Inches(3.72), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_2 = [
        "NFKC fold: normalizes stylized bold scripts (𝐌𝐃𝐌𝐀 -> MDMA).",
        "De-obfuscation: collapses spacing and computes evasion score."
    ]
    add_card_text(slide, Inches(3.72), col_y, col_w, col_h, "2. PROCESS", bullets_2, title_color=NAVY, bullet_size=13, space_after=12)
    
    # Arrow 2
    draw_arrow(slide, Inches(6.48), Inches(3.8), Inches(0.17), Inches(0.15), GOLD)
    
    # Column 3: The Brain (Hybrid Classifier)
    add_card(slide, Inches(6.69), col_y, col_w, col_h, GOLD, WHITE)
    bullets_3 = [
        "Rules Engine: checks substance, emojis, and bot commands.",
        "Scikit-Learn ML: calibrated regression context scores.",
        "Claude Haiku LLM: resolves ambiguous borderline cases."
    ]
    add_card_text(slide, Inches(6.69), col_y, col_w, col_h, "3. HYBRID AI", bullets_3, title_color=NAVY, bullet_size=13, space_after=12)
    
    # Arrow 3
    draw_arrow(slide, Inches(9.45), Inches(3.8), Inches(0.17), Inches(0.15), GOLD)
    
    # Column 4: Triage & Delivery
    add_card(slide, Inches(9.66), col_y, col_w, col_h, NAVY, WHITE)
    bullets_4 = [
        "UPI Link: resolves cross-platform storefront operator networks.",
        "Risk Rollup: triage priorities.",
        "Dossier: SHA-256 evidence hashing and Section 63 BSA forms."
    ]
    add_card_text(slide, Inches(9.66), col_y, col_w, col_h, "4. DELIVERABLE", bullets_4, title_color=NAVY, bullet_size=13, space_after=12)

def create_ingestion_slide(prs):
    """Slide 6: Multi-Platform Ingestion (Light, 2 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "5. Ingestion: Police-Safe Data Gathering")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(5.6)
    
    # Left Column: Telegram Live Scraper
    add_card(slide, Inches(0.75), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_l = [
        "Official MTProto API: Integrates via Telethon library. Connects directly to Telegram without triggering web-scraper blocks.",
        "Saved Session Token: One-time interactive login creates 'telegram.session'. From then on, the backend executes headlessly.",
        "Non-blocking Scrape Jobs: Executed on Django background threads, keeping the dashboard UI responsive while scanning."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "Live Ingestion: Telegram API", bullets_l, title_color=NAVY, bullet_size=14, space_after=16)
    
    # Right Column: Instagram/WhatsApp Forensic Upload
    add_card(slide, Inches(6.983), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_r = [
        "Compliant Bio & Post Imports: Accepts manual profile JSON uploads, eliminating account-ban risks of instaloader/scraping.",
        "WhatsApp Export Parser: Parses native chat export .txt files. Uses regex to extract senders, message content, and timestamps.",
        "Common Python Currency: All data maps to unified RawMessage and RawAccount structures, simplifying analysis."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "Forensic Uploads: IG & WhatsApp", bullets_r, title_color=NAVY, bullet_size=14, space_after=16)

def create_preprocessing_slide(prs):
    """Slide 7: Preprocessing: Unmasking Obfuscated Text (Light, 2 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "6. Preprocessing: Defeating Evasion Tactics")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(5.6)
    
    # Left Column: Preprocessing pipeline
    add_card(slide, Inches(0.75), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_l = [
        "NFKC Conversion: Folds mathematical script characters (e.g. 𝐌𝐃𝐌𝐀) back into regular letters (MDMA).",
        "Gaps Collapse: Normalizes whitespace and strips zero-width non-joiners.",
        "Heuristic Recovery: Restores letter repetitions (weeeed -> weed) and spacing (m d m a -> mdma).",
        "Evasion suspicion score: Calculates how much the text changed during normalization, increasing suspicion multiplier."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "Preprocessing Pipeline", bullets_l, title_color=NAVY, bullet_size=14, space_after=14)
    
    # Right Column: Visual Transformation Case
    add_card(slide, Inches(6.983), col_y, col_w, col_h, GOLD, WHITE)
    bullets_r = [
        "RAW TARGET TEXT: '𝐌 𝐃 𝐌 𝐀 🔌 cod available safe delivery dm to order'",
        "NFKC NORMALIZED: 'M D M A 🔌 cod available safe delivery dm to order'",
        "DE-OBFUSCATED: 'mdma 🔌 cod available safe delivery dm to order'",
        "EVASION METRICS: Obfuscation score is computed at 0.62. This score is fed directly into the ML feature matrix as a suspicion signal."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "Preprocessing Visual Case", bullets_r, title_color=NAVY, bullet_size=14, space_after=14)

def create_classifier_slide(prs):
    """Slide 8: The Brain: Three-Stage Hybrid Classifier (Light, 3 Columns + 2 arrows)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "7. The Brain: Three-Stage Hybrid Classifier")
    
    col_y = Inches(1.8)
    col_h = Inches(4.7)
    col_w = Inches(3.68)
    
    # Col 1: Rules
    add_card(slide, Inches(0.75), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_1 = [
        "Explainable Flags: instant keyword, phrase, emoji, and price matches.",
        "Traceability: records exact tokens that triggered suspicion."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "Stage 1: Rule Engine", bullets_1, title_color=NAVY, bullet_size=13, space_after=14)
    
    # Arrow 1
    draw_arrow(slide, Inches(4.51), Inches(3.8), Inches(0.24), Inches(0.15), GOLD)
    
    # Col 2: ML
    add_card(slide, Inches(4.83), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_2 = [
        "TF-IDF Vectors: analyzes word and character n-grams.",
        "Calibrated Regression: predicts probability, catching unseen slang.",
        "Feature Engineering: digit, uppercase, and obfuscation ratios."
    ]
    add_card_text(slide, Inches(4.83), col_y, col_w, col_h, "Stage 2: Machine Learning", bullets_2, title_color=NAVY, bullet_size=13, space_after=14)
    
    # Arrow 2
    draw_arrow(slide, Inches(8.59), Inches(3.8), Inches(0.24), Inches(0.15), GOLD)
    
    # Col 3: LLM
    add_card(slide, Inches(8.91), col_y, col_w, col_h, GOLD, WHITE)
    bullets_3 = [
        "Claude Haiku: inspects ambiguous scores (0.35-0.75 probability).",
        "Context Safeguard: filters out news, recovery logs, and jokes.",
        "Hinglish Slang Referee: understands deep cultural metaphors."
    ]
    add_card_text(slide, Inches(8.91), col_y, col_w, col_h, "Stage 3: LLM Referee", bullets_3, title_color=NAVY, bullet_size=13, space_after=14)

def create_scoring_slide(prs):
    """Slide 9: Risk Rollup Math & Threat Triage (Light, 2 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "8. Risk Rollup Math & Threat Triage")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(5.6)
    
    # Left Column: Rollup Formula
    add_card(slide, Inches(0.75), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_l = [
        "Account Risk rollup: Score = (Worst Message * 0.40) + (Avg Message * 0.35) + (Flagged Ratio * 10 * 0.25).",
        "Worst Message: Flags quiet accounts posting a single blatant price menu.",
        "Avg & Ratio: Ranks danger based on volume and frequency of sales chat."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "Mathematical Rollup", bullets_l, title_color=NAVY, bullet_size=14, space_after=16)
    
    # Right Column: Actionable Triage
    add_card(slide, Inches(6.983), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_r = [
        "Automation Bonus: Adds +1.0 score to prioritize automated storefront bots.",
        "Actionable Risk Bands: CRITICAL (>= 7.0), HIGH (>= 4.0), MEDIUM (>= 2.0), LOW (< 2.0).",
        "Operational Target Feed: Directs investigator focus to high-priority targets immediately."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "Threat Triage", bullets_r, title_color=NAVY, bullet_size=14, space_after=16)

def create_linking_slide(prs):
    """Slide 10: Cross-Platform Entity Linking via UPI ID (Light, 2 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "9. Cross-Platform Entity Resolution via UPI")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(5.6)
    
    # Left Column: UPI Extraction
    add_card(slide, Inches(0.75), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_l = [
        "UPI Handle Parsing: Regex searches normalized bio text and message history for UPI handles (e.g. name@upi, name@ybl).",
        "Defensible OSINT Linkage: Utilizes public payment addresses published by dealers, making links legally verifiable.",
        "Multi-Platform Map: Connects separate Instagram advertising profiles and Telegram delivery bots to a single operator."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "UPI Payment Extraction", bullets_l, title_color=NAVY, bullet_size=14, space_after=16)
    
    # Right Column: Visual Network Cluster
    add_card(slide, Inches(6.983), col_y, col_w, col_h, GOLD, WHITE)
    bullets_r = [
        "UPI Hub Node: UPI ID serves as the central anchor (hub) in a cluster.",
        "Account Spoke Nodes: Surrounding profiles are plotted as nodes (spokes) colored by risk.",
        "Visual Intelligence: Dashboard renders clickable SVG hub-and-spoke graphs. Clicking a node opens its evidence drawer."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "Entity Resolution Networks", bullets_r, title_color=NAVY, bullet_size=14, space_after=16)

def create_dashboard_slide(prs):
    """Slide 11: The Investigator Dashboard (Light, 2 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "10. User Experience: Investigator Dashboard")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(5.6)
    
    # Left Column: Dashboard UI
    add_card(slide, Inches(0.75), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_l = [
        "Risk Filters: Instantly segments accounts by severity bands and platforms.",
        "Alert Banner: Dynamically highlights the single riskiest target in the current scan batch.",
        "Live Ingestion Monitor: Displays Telethon connection status, scraper status, and watchlist."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "Interactive Dashboard UI", bullets_l, title_color=NAVY, bullet_size=14, space_after=16)
    
    # Right Column: Evidence Drawer
    add_card(slide, Inches(6.983), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_r = [
        "Inspectable Triage: Displays detailed score rollups and ingestion sources.",
        "Highlighted Tokens: Shows flagged messages with color-coded terms (red for substances, amber for behavior).",
        "Dossier Generator: One-click export to compile legal documentation and SHA-256 hashes."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "Evidence Drawer & Dossier", bullets_r, title_color=NAVY, bullet_size=14, space_after=16)

def create_metrics_slide(prs):
    """Slide 12: Technical Performance & Legal Admissibility (Light, 2 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, LIGHT_BG)
    add_header_and_footer(slide, "11. Technical Performance & Legal Admissibility")
    
    col_y = Inches(1.7)
    col_h = Inches(4.9)
    col_w = Inches(5.6)
    
    # Left Column: Tested Accuracy & Validation
    add_card(slide, Inches(0.75), col_y, col_w, col_h, BORDER_GRAY, WHITE)
    bullets_l = [
        "Leak-Proof Splits: Labeled messages are split deterministically via text hashing, preventing test leaks.",
        "Bilingual Model Performance: 97.1% Precision, 100% Recall, and 98.5% F1-Score on bilingual dataset.",
        "UI Warning Safeguard: Alerts user if test set size is too small (N < 50) for production metrics."
    ]
    add_card_text(slide, Inches(0.75), col_y, col_w, col_h, "Tested Accuracy & Validation", bullets_l, title_color=NAVY, bullet_size=14, space_after=16)
    
    # Right Column: Indian Legal Admissibility
    add_card(slide, Inches(6.983), col_y, col_w, col_h, GOLD, WHITE)
    bullets_r = [
        "SHA-256 Hashing: Server-side hashing proves evidence text integrity since capture.",
        "Section 63 BSA, 2023: Generates electronic admissibility certificate templates.",
        "Section 91 BNSS, 2023: Pre-fills request templates outlining identifiers and hashes to compel platform subscriber logs."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "Indian Legal Standards", bullets_r, title_color=NAVY, bullet_size=14, space_after=16)

def create_roadmap_slide(prs):
    """Slide 13: Gwalior Police Deployment Roadmap (Dark Navy Theme, 2 Columns)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, NAVY)
    
    # Gold decorative top bar
    accent_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.2))
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = GOLD
    accent_bar.line.fill.background()
    
    # Gold vertical stripe on left
    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.5), Inches(0.08), Inches(4.5))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = GOLD
    stripe.line.fill.background()
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.9), Inches(0.6), Inches(11.5), Inches(0.8))
    tf = title_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "12. Future Scale & Gwalior Cyber Cell Integration"
    p.font.name = HEADER_FONT
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = GOLD
    
    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(0.9), Inches(1.3), Inches(11.5), Inches(0.5))
    tf_sub = subtitle_box.text_frame
    p_sub = tf_sub.paragraphs[0]
    p_sub.text = "Project Summary & Roadmap to Production"
    p_sub.font.name = BODY_FONT
    p_sub.font.size = Pt(18)
    p_sub.font.color.rgb = WHITE
    
    col_y = Inches(2.0)
    col_h = Inches(4.4)
    col_w = Inches(5.6)
    
    # Left Column: Enterprise Scaling (Navy fill, gold border)
    add_card(slide, Inches(0.9), col_y, col_w, col_h, GOLD, NAVY)
    bullets_l = [
        "Enterprise Architecture Ready: Scalable migration to PostgreSQL, Celery task workers, and Redis broker.",
        "Interception Integration: Adapts to parse text feeds from network intercept endpoints."
    ]
    add_card_text(slide, Inches(0.9), col_y, col_w, col_h, "Enterprise Scaling", bullets_l, title_color=GOLD, body_color=WHITE, bullet_size=14, space_after=16, bold_lead_color=GOLD)
    
    # Right Column: Secure slang db
    add_card(slide, Inches(6.983), col_y, col_w, col_h, GOLD, NAVY)
    bullets_r = [
        "Confidential Slang Module: Dictionary updates live in local databases, not source code, keeping police methods secure.",
        "Impact: Replaces manual surveillance with automated triage, entity resolution, and court-admissible dossiers."
    ]
    add_card_text(slide, Inches(6.983), col_y, col_w, col_h, "Operational Impact", bullets_r, title_color=GOLD, body_color=WHITE, bullet_size=14, space_after=16, bold_lead_color=GOLD)

# Generate all slides
create_title_slide(prs)
create_threat_slide(prs)
create_evasion_slide(prs)
create_solution_overview_slide(prs)
create_workflow_slide(prs)
create_ingestion_slide(prs)
create_preprocessing_slide(prs)
create_classifier_slide(prs)
create_scoring_slide(prs)
create_linking_slide(prs)
create_dashboard_slide(prs)
create_metrics_slide(prs)
create_roadmap_slide(prs)

# Save presentation
output_path = "/home/lenovo/Documents/hackathon/narcoscopeAI_/NarcoScope_Gwalior_Police_Cybercell.pptx"
prs.save(output_path)
print(f"Enhanced 13-slide Presentation saved to: {output_path}")
