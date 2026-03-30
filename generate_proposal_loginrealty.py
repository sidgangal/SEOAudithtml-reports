"""
Generate SEO & AI Search Proposal for Login Realty
Requires: python-docx (pip install python-docx)
Run: source .venv/bin/activate && python generate_proposal_loginrealty.py
"""

from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml

# ─── Color Palette ───────────────────────────────────────────────
ACCENT = RGBColor(0x4D, 0x9F, 0xFF)
DARK = RGBColor(0x1A, 0x1A, 0x2E)
GRAY = RGBColor(0x66, 0x66, 0x80)
TEXT = RGBColor(0x33, 0x33, 0x33)
RED = RGBColor(0xFF, 0x4D, 0x4D)
GREEN = RGBColor(0x2D, 0x8A, 0x4E)
LIGHT_BG = "F5F5FA"
HEADER_BG = "1A1A2E"
GREEN_BG = "E8F5E9"

doc = Document()

# ─── Page Setup ──────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

# ─── Style Configuration ────────────────────────────────────────
style_normal = doc.styles["Normal"]
style_normal.font.name = "Calibri"
style_normal.font.size = Pt(11)
style_normal.font.color.rgb = TEXT
style_normal.paragraph_format.line_spacing = 1.15
style_normal.paragraph_format.space_after = Pt(6)

for level, size in [(1, 28), (2, 18), (3, 14)]:
    style = doc.styles[f"Heading {level}"]
    style.font.name = "Calibri"
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = DARK


# ─── Helper Functions ────────────────────────────────────────────
def add_para(text, bold=False, italic=False, color=None, size=None,
             alignment=None, space_after=None, space_before=None, style=None):
    p = doc.add_paragraph(style=style)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color
    if size:
        run.font.size = Pt(size)
    run.font.name = "Calibri"
    if alignment is not None:
        p.alignment = alignment
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    if space_before is not None:
        p.paragraph_format.space_before = Pt(space_before)
    return p


def add_rich_para(segments, alignment=None, space_after=None, space_before=None):
    p = doc.add_paragraph()
    for seg in segments:
        text = seg[0]
        bold = seg[1] if len(seg) > 1 else False
        italic = seg[2] if len(seg) > 2 else False
        color = seg[3] if len(seg) > 3 else None
        size = seg[4] if len(seg) > 4 else None
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.name = "Calibri"
        if color:
            run.font.color.rgb = color
        if size:
            run.font.size = Pt(size)
    if alignment is not None:
        p.alignment = alignment
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    if space_before is not None:
        p.paragraph_format.space_before = Pt(space_before)
    return p


def set_cell_shading(cell, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def add_table(headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    # Header row
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(h)
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.size = Pt(10)
        run.font.name = "Calibri"
        set_cell_shading(cell, HEADER_BG)

    # Data rows
    for r_idx, row_data in enumerate(rows):
        for c_idx, val in enumerate(row_data):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = ""
            p = cell.paragraphs[0]
            run = p.add_run(str(val))
            run.font.size = Pt(10)
            run.font.name = "Calibri"
            run.font.color.rgb = TEXT
            if r_idx % 2 == 1:
                set_cell_shading(cell, LIGHT_BG)

    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Inches(w)

    doc.add_paragraph()
    return table


def add_bullet(text, bold_prefix=None):
    p = doc.add_paragraph(style="List Bullet")
    if bold_prefix:
        run = p.add_run(bold_prefix)
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(11)
        run = p.add_run(text)
        run.font.name = "Calibri"
        run.font.size = Pt(11)
    else:
        run = p.add_run(text)
        run.font.name = "Calibri"
        run.font.size = Pt(11)
    return p


def add_divider():
    add_para("_" * 60, color=RGBColor(0xCC, 0xCC, 0xCC), size=8,
             alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=12, space_before=12)


# ═══════════════════════════════════════════════════════════════════
# COVER PAGE
# ═══════════════════════════════════════════════════════════════════
for _ in range(6):
    doc.add_paragraph()

add_para("SEO & AI Search Proposal", bold=True, size=32,
         alignment=WD_ALIGN_PARAGRAPH.CENTER, color=DARK, space_after=4)
add_divider()
add_para("Prepared for", size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER,
         color=GRAY, space_after=4)
add_para("Login Realty", bold=True, size=22,
         alignment=WD_ALIGN_PARAGRAPH.CENTER, color=DARK, space_after=24)
add_para("Prepared by", size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER,
         color=GRAY, space_after=4)
add_para("TheStacc", bold=True, size=14,
         alignment=WD_ALIGN_PARAGRAPH.CENTER, color=DARK, space_after=4)
add_para("thestacc.com", size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER,
         color=ACCENT, space_after=36)
add_para("March 2026  |  Confidential", size=11,
         alignment=WD_ALIGN_PARAGRAPH.CENTER, color=GRAY)

doc.add_page_break()


# ═══════════════════════════════════════════════════════════════════
# SECTION 1: EXECUTIVE SUMMARY
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("1. Executive Summary", level=1)

doc.add_paragraph(
    "We conducted a comprehensive SEO audit of loginrealty.com, analysing all 33 indexed "
    "pages across 14 SEO dimensions. We benchmarked Login Realty against five direct "
    "competitors in India's commercial real estate advisory market: Vestian (797 pages), "
    "The Guardians Real Estate (147 pages), Address Advisors (101 pages), Prudential Realty "
    "(39 pages), and XRE Consultants (18 pages). Performance, structured data, content depth, "
    "and technical SEO were evaluated using Lighthouse, PageSpeed Insights API, and manual crawl analysis."
)

doc.add_paragraph(
    "Login Realty scored 61 out of 100 -- in the Fair range. The site has genuine technical "
    "strengths: a 120ms server response time (fastest in the competitive set), deep service "
    "page content averaging 2,300 words, and strong internal linking at 37 links per page. "
    "However, the two biggest gaps are content volume (33 pages vs. competitors with 100-800) "
    "and structured data (only 1 of 33 pages has JSON-LD schema markup). These are the primary "
    "reasons Login Realty is invisible for high-value searches like \"GCC setup India\" (590-1,000 "
    "monthly searches), \"warehouse for rent Bangalore\" (1,800-2,900), and \"office space for rent "
    "Bangalore\" (4,400-6,600)."
)

doc.add_paragraph(
    "We recommend the Growth plan: 30 SEO-optimised articles per month plus Google Business "
    "Profile optimisation, at INR 7,500/month (INR 90,000/year). Combined with one-time technical "
    "fixes (schema markup, title tag corrections, zombie URL redirects) that Login Realty's "
    "development team can complete in 1-2 weeks, this positions Login Realty to reach 150+ "
    "indexed pages and 5,000+ monthly organic sessions within 6 months. The Scalar plan is "
    "available as a Phase 2 upgrade once content velocity proves ROI."
)

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 2: CURRENT SEO AUDIT -- KEY FINDINGS
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("2. Current SEO Audit -- Key Findings", level=1)

doc.add_heading("2.1 Audit Summary", level=2)

add_table(
    ["SEO Metric", "Login Realty", "Industry Benchmark"],
    [
        ["Indexed Pages", "33", "100-500+"],
        ["Blog Posts Published", "9", "50-100+"],
        ["Avg Word Count (Services)", "~2,300", "1,500+"],
        ["Avg Word Count (Blog)", "~1,200", "1,500+"],
        ["Publishing Frequency", "Sporadic", "2-4x per week"],
        ["Schema / Structured Data", "1 of 33 pages", "All pages (FAQ, Org, Article)"],
        ["Internal Linking", "37 links/page (strong)", "15-25 links/page"],
        ["Analytics Tracking", "GA4 + LinkedIn Insight", "GA4 + GTM + conversion"],
        ["Overall SEO Score", "61 / 100 (Fair)", "70+ / 100"],
        ["TTFB (Server Response)", "120ms (excellent)", "< 800ms"],
        ["AI Crawler Access", "Not blocked (good)", "Not blocked"],
        ["Image Alt Text Coverage", "71% avg", "90%+"],
    ],
    col_widths=[2.2, 2.2, 2.2],
)

doc.add_heading("2.2 Critical Issues", level=2)

add_bullet(
    " Only 1 of 33 pages has JSON-LD schema markup. The /global-capability-centers "
    "page has Article, FAQPage, Organization, WebPage, and Place schema. The remaining "
    "32 pages have zero structured data -- no Organization, no LocalBusiness, no Service, "
    "no BreadcrumbList. This means Google cannot generate rich results (FAQ dropdowns, "
    "knowledge panels, service cards) for Login Realty.",
    bold_prefix="Schema Markup Nearly Absent:"
)
add_bullet(
    " With 33 total pages and 9 blog posts, Login Realty has a fraction of competitor "
    "content. Vestian publishes 462 articles. The Guardians has 118. Address Advisors has "
    "53. Every missing article is a missed organic entry point.",
    bold_prefix="Content Volume Gap (24x):"
)
add_bullet(
    " Google still indexes the old www.loginrealty.com/about-us.php URL, which returns a "
    "404 on the new site. Old URLs like /about-us, /services, /career properly 308-redirect, "
    "but /about-us.php was missed. This wastes crawl budget and creates a broken user experience.",
    bold_prefix="Zombie URL (/about-us.php):"
)
add_bullet(
    " The /property-types/villas page title reads \"Login Reality\" instead of \"Login Realty.\" "
    "The /property-management-services page title says \"Asset Management\" despite the URL "
    "saying property-management-services. Five core pages have generic titles: \"About Us\" "
    "(8 chars), \"Contact Us\" (10 chars), \"Careers\" (7 chars).",
    bold_prefix="Title Tag Errors:"
)
add_bullet(
    " Five pages have 0% image alt text: /founder, /property-management-services, "
    "/industrial-space, /warehouse-space, and /villas.",
    bold_prefix="Missing Image Alt Text:"
)
add_bullet(
    " No HSTS, X-Content-Type-Options, X-Frame-Options, or Referrer-Policy headers. "
    "The X-Powered-By: Next.js header exposes server technology.",
    bold_prefix="Missing Security Headers:"
)

doc.add_heading("2.3 What Login Realty Does Well", level=2)

add_bullet(
    " 120ms time-to-first-byte with full page load in 177ms. DNS resolves in 2.5ms. "
    "This is the fastest server response in the competitive set -- faster than Vestian, "
    "Address Advisors, and The Guardians.",
    bold_prefix="Lightning-Fast Server Performance: "
)
add_bullet(
    " 11 service pages averaging ~2,300 words each. The /global-capability-centers page "
    "(3,350 words), /property-consultants (3,000 words), and /lease-advisory (2,900 words) "
    "provide genuine depth that most competitors' service pages lack.",
    bold_prefix="Deep Service Page Content: "
)
add_bullet(
    " Average 37 internal links per page. 39 unique internal paths reachable from "
    "the homepage. No orphan pages. This is stronger than industry benchmarks (15-25).",
    bold_prefix="Strong Internal Linking Architecture: "
)
add_bullet(
    " Old URL paths from the previous site properly 308-redirect to the new Next.js "
    "structure. www-to-non-www 301 redirect is correctly configured.",
    bold_prefix="Clean Site Migration: "
)
add_bullet(
    " GA4 (G-TNXZ0JQFZT) and LinkedIn Insight Tag are already installed, providing a "
    "baseline for measuring organic growth from day one.",
    bold_prefix="Analytics Foundation in Place: "
)
add_bullet(
    " GCC advisory is a service only Login Realty and Vestian offer among the competitors "
    "analysed. This is a high-value niche with growing search demand (590-1,000 monthly searches "
    "for \"GCC setup India\").",
    bold_prefix="Unique GCC Advisory Positioning: "
)

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 3: MARKET OPPORTUNITY & KEYWORD LANDSCAPE
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("3. Market Opportunity & Keyword Landscape", level=1)

doc.add_paragraph(
    "Bangalore's commercial real estate market generates an estimated 20,000-35,000+ monthly "
    "searches across the keyword clusters relevant to Login Realty's services. The highest-volume "
    "clusters (office space, coworking) are dominated by portals (99acres, MagicBricks, NoBroker). "
    "The real opportunity lies in mid-volume, high-intent clusters where advisory firms can rank "
    "with authoritative content: GCC setup, warehouse/industrial space, lease advisory, tenant "
    "representation, and NRI investment."
)

add_table(
    ["Keyword Cluster", "Est. Monthly Volume", "Difficulty", "Login Realty Status"],
    [
        ["Office Space for Rent Bangalore\n\"furnished office bangalore\", \"small office rent whitefield\"", "4,400-6,600", "High", "Has /it-park-office-space only"],
        ["Warehouse for Rent Bangalore\n\"godown for rent peenya\", \"warehouse space electronic city\"", "1,800-2,900", "Medium", "Has /warehouse-space (1 page)"],
        ["Commercial Real Estate Bangalore\n\"commercial property investment bangalore\"", "1,600-2,400", "High", "Homepage targets this"],
        ["NRI Real Estate Investment India\n\"NRI property investment bangalore\", \"NRI commercial property\"", "1,300-2,400", "Medium-High", "1 blog post (currency fluctuation)"],
        ["Business Valuation Services India\n\"property valuation bangalore\", \"RE valuation consultant\"", "1,000-1,600", "Medium-High", "Has /business-valuation (1 page)"],
        ["GCC Setup India\n\"global capability center bangalore\", \"GCC real estate india\"", "590-1,000", "Low-Medium", "Has /global-capability-centers (1 page)"],
        ["Property Management Bangalore\n\"commercial property mgmt\", \"NRI property management\"", "720-1,300", "Medium", "Has 2 pages (services + management)"],
        ["Industrial Space for Rent Bangalore\n\"industrial shed bangalore\", \"factory space rent\"", "800-1,300", "Medium", "Has /industrial-space (1 page)"],
        ["Coworking Space Bangalore\n\"coworking indiranagar\", \"affordable coworking bangalore\"", "8,100-12,000", "Very High", "Has /coworking-spaces (property type)"],
        ["IT Park Office Space\n\"office in whitefield IT park\", \"IT park electronic city\"", "480-880", "Medium", "Has /it-park-office-space (1 page)"],
        ["Commercial Lease Advisory\n\"office lease consultant\", \"lease negotiation bangalore\"", "70-170", "Low", "Has /lease-advisory (1 page)"],
        ["Tenant Representation India\n\"tenant broker india\", \"corporate tenant advisory\"", "50-110", "Low", "Has /tenant-representation (1 page)"],
    ],
    col_widths=[2.4, 1.2, 1.0, 2.0],
)

add_rich_para([
    ("Total addressable monthly search volume: ", False, False, TEXT),
    ("~21,000-35,000+ searches/month", True, False, GREEN),
    (" across Login Realty's service areas. The GCC, warehouse, industrial, and lease advisory "
     "clusters represent the best ROI: medium volume with low-to-medium competition where "
     "authoritative content from a practising advisory firm will outrank generic portal listings.", False, False, TEXT),
], space_after=12)

doc.add_heading("3.1 Traffic Projection Methodology", level=2)
doc.add_paragraph(
    "Our 5,000+ monthly sessions projection is based on conservative assumptions: targeting "
    "the medium-difficulty clusters (GCC, warehouse, industrial, property management, IT park, "
    "lease advisory, tenant representation) with a combined volume of ~5,500-8,000 searches/month. "
    "Assuming top-20 rankings on 50+ keywords by month 6 with average CTRs of 2-8% (position-dependent), "
    "this yields 3,000-6,000+ clicks/month. We use 5,000 as the midpoint. We do not project traffic "
    "from the high-difficulty clusters (coworking, office space, commercial RE) where portals dominate -- "
    "those are bonus upside, not the baseline."
)

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 4: THE STACC SERVICE MODULES
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("4. TheStacc Service Modules", level=1)

doc.add_heading("Module 1: Content SEO -- Blog Automation", level=2)
doc.add_paragraph(
    "Our AI content pipeline generates 30 SEO-optimised articles per month, each with proper "
    "heading hierarchy, schema markup, internal linking, and keyword targeting. Articles are "
    "tailored to Login Realty's voice and expertise areas."
)
add_para("For Login Realty, this means:", bold=True, space_after=4)
add_bullet(
    " 8-10 GCC-focused articles per month targeting \"GCC setup India\", \"global capability center "
    "bangalore\", \"GCC real estate advisory\" and related long-tails. This cluster has the lowest "
    "competition and highest commercial intent for Login Realty.",
    bold_prefix="GCC Content Cluster:"
)
add_bullet(
    " 6-8 Bangalore location pages: \"Office Space in Whitefield\", \"Warehouse for Rent in Peenya\", "
    "\"IT Parks Near Electronic City\". City-specific content captures local search intent.",
    bold_prefix="City-Targeted Pages:"
)
add_bullet(
    " 4-5 buyer guides and comparisons: \"Complete Guide to Commercial Leasing in India\", "
    "\"Warehouse vs. Industrial Space: Which Does Your Business Need?\", \"NRI Property Investment: "
    "Bangalore vs. Hyderabad\".",
    bold_prefix="Buying Guides:"
)
add_bullet(
    " 4-5 authority articles leveraging Mr. K.P. Shetty's 20+ years of experience: market "
    "analysis, trend reports, regulatory updates, and expert commentary on Bangalore CRE.",
    bold_prefix="Authority Content:"
)
add_bullet(
    " 3-4 service deep-dives expanding on existing pages: \"What Does a Tenant Representative "
    "Actually Do?\", \"Asset Management vs. Property Management: Key Differences\".",
    bold_prefix="Topical Expansion:"
)

doc.add_heading("Module 2: Local SEO -- Google Business Profile Optimisation", level=2)
doc.add_paragraph(
    "Google Business Profile (GBP) is critical for Login Realty since clients search for "
    "\"commercial real estate near me\" and \"property consultants in Bangalore.\" GBP optimisation "
    "puts Login Realty in the local Map Pack."
)
add_bullet(" Claim, verify, and fully optimise the GBP listing with services, photos, "
           "business hours, and service areas.", bold_prefix="GBP Setup:")
add_bullet(" 2-3 Google Posts per week highlighting market insights, new listings, "
           "and service announcements.", bold_prefix="Weekly Posts:")
add_bullet(" Strategy for generating and responding to Google Reviews from Login Realty's "
           "700+ client base.", bold_prefix="Review Generation:")
add_bullet(" Ensure Name, Address, Phone consistency across Google, LinkedIn, Justdial, "
           "Sulekha, and industry directories.", bold_prefix="NAP Consistency:")
add_bullet(" Monthly GBP performance report: impressions, calls, direction requests, "
           "website clicks.", bold_prefix="Reporting:")

doc.add_heading("Module 3: Scalar Plan -- Programmatic SEO (Phase 2)", level=2)
doc.add_paragraph(
    "Available as an upgrade after 3-6 months of Growth plan results. The Scalar plan adds "
    "high-volume programmatic content generation, advanced technical SEO infrastructure, and "
    "dedicated account management."
)
add_bullet(" 100+ city/location pages generated programmatically: \"Office Space in [Area]\" "
           "for every major Bangalore locality, expanding to Hyderabad, Chennai, Mumbai.",
           bold_prefix="High-Volume Generation:")
add_bullet(" Automated schema injection, XML sitemap management, redirect monitoring, "
           "and crawl budget optimisation.", bold_prefix="Technical SEO Infrastructure:")
add_bullet(" Automated competitor content monitoring: alert when Vestian, Address Advisors, "
           "or The Guardians publish new content in your keyword clusters.",
           bold_prefix="Competitive Intelligence:")
add_bullet(" Landing page optimisation, CTA placement, and funnel analysis for blog-to-lead "
           "conversion.", bold_prefix="Conversion Optimisation:")
add_bullet(" Monthly strategy calls, quarterly business reviews, priority support.",
           bold_prefix="Dedicated Account Management:")

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 4B: DETAILED CONTENT STRATEGY
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("4B. Detailed Content Strategy", level=1)

doc.add_heading("4B.1 First 90-Day Content Calendar", level=2)

add_table(
    ["Week", "Articles", "Topics", "Target Keywords"],
    [
        ["Week 1-2", "8", "GCC pillar content + Bangalore office guides",
         "\"GCC setup India\", \"office space whitefield\", \"global capability center bangalore\""],
        ["Week 3-4", "12", "Warehouse/industrial + NRI investment + lease guides",
         "\"warehouse rent peenya\", \"NRI property investment\", \"commercial lease bangalore\""],
        ["Week 5-8", "20", "Location pages + comparison content + service deep-dives",
         "\"IT park electronic city\", \"property management vs asset management\""],
        ["Week 9-12", "30", "Full production cadence: all clusters + refreshes",
         "\"business valuation services\", \"tenant representation\", expanded city coverage"],
    ],
    col_widths=[1.0, 0.8, 2.0, 2.8],
)

doc.add_heading("4B.2 Sample Article Titles (15 Examples)", level=2)

sample_titles = [
    "Complete Guide to Setting Up a Global Capability Center (GCC) in Bangalore 2026",
    "GCC Real Estate Costs in Bangalore vs. Hyderabad vs. Chennai: A Data-Driven Comparison",
    "Top 10 IT Parks in Bangalore for GCC and Enterprise Office Space",
    "Warehouse for Rent in Peenya Industrial Area: Pricing, Sizes, and Availability Guide",
    "NRI Guide to Commercial Real Estate Investment in Bangalore: Tax, Legal, and ROI",
    "Office Space in Whitefield: Complete Area Guide for Corporate Tenants",
    "Commercial Lease Negotiation in India: 7 Clauses Every Tenant Must Review",
    "Login Realty vs. Vestian: Choosing the Right CRE Advisory Partner in India",
    "Industrial Space for Rent Near Electronic City: What to Look For",
    "What Does a Tenant Representative Actually Do? A Guide for Corporate Occupiers",
    "Bangalore Commercial Real Estate Market Report Q1 2026",
    "How to Choose Between Furnished, Unfurnished, and Managed Office Space",
    "Force Majeure in Commercial Leases: Post-COVID Best Practices for Indian Businesses",
    "Property Management Services in Bangalore: What's Included and What to Expect",
    "5 Signs Your Business Has Outgrown Its Current Office Space",
]
for title in sample_titles:
    add_bullet(title)

doc.add_heading("4B.3 Technical Fix Implementation Checklist", level=2)

add_table(
    ["Fix", "Priority", "Effort", "Owner"],
    [
        ["Add JSON-LD schema to all 33 pages\n(Organization + LocalBusiness on homepage, Service on service pages,\nArticle on blog, BreadcrumbList sitewide, FAQPage on FAQ sections)", "P0", "3-4 hrs", "Dev team"],
        ["Fix title tag typo: \"Login Reality\" -> \"Login Realty\" on /villas", "P0", "5 min", "Dev team"],
        ["Add 301 redirect: /about-us.php -> /about", "P0", "10 min", "Dev team"],
        ["Fix /property-management-services title/URL mismatch", "P1", "15 min", "Dev team"],
        ["Optimise 5 generic titles (About Us, Contact, Careers, Blog, Property Types)\nto include brand name + keywords", "P1", "30 min", "Dev team"],
        ["Shorten 7 blog titles to under 60 chars", "P1", "20 min", "Dev team / TheStacc"],
        ["Add alt text to images on 5 pages with 0% coverage", "P1", "30 min", "Dev team"],
        ["Fix meta description lengths on 17 pages (8 too long, 9 too short)", "P1", "1 hr", "TheStacc"],
        ["Install GTM + Facebook Pixel for retargeting", "P1", "1 hr", "Dev team"],
        ["Add security headers in nginx\n(HSTS, X-Content-Type-Options, X-Frame-Options)", "P2", "30 min", "Dev team"],
        ["Add preconnect hints for Google Fonts, GTM", "P2", "10 min", "Dev team"],
        ["Remove X-Powered-By: Next.js header", "P2", "5 min", "Dev team"],
    ],
    col_widths=[3.5, 0.6, 0.8, 1.2],
)

doc.add_heading("4B.4 Competitor-Specific Content Gap Analysis", level=2)

doc.add_paragraph(
    "Each competitor has content that Login Realty should match or surpass:"
)
add_rich_para([
    ("Vestian ", True), ("(vestian.com)", False, False, GRAY),
], space_after=2)
add_bullet("~31 market reports (Login Realty has 0) -- e.g., city-wise office absorption data")
add_bullet("~80 case studies (Login Realty has 0) -- client success stories with metrics")
add_bullet("GCC advisory landing pages with data on 30+ global office locations")

add_rich_para([
    ("Address Advisors ", True), ("(addressadvisors.com)", False, False, GRAY),
], space_after=2, space_before=8)
add_bullet("City-specific warehouse pages for Bangalore, Hyderabad, Chennai localities")
add_bullet("~53 blog posts with strong local keyword targeting")
add_bullet("RealEstateAgent schema markup (Login Realty has none)")

add_rich_para([
    ("The Guardians ", True), ("(theguardiansindia.com)", False, False, GRAY),
], space_after=2, space_before=8)
add_bullet("~75 media/news articles building authority and backlinks")
add_bullet("Product schema with aggregate ratings (4.7/5) -- rich result eligible")
add_bullet("BreadcrumbList schema across all pages")

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 5: WHY THESTACC VS THE ALTERNATIVES
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("5. Why TheStacc vs. the Alternatives", level=1)

doc.add_heading("5.1 Head-to-Head Comparison", level=2)

add_table(
    ["", "Freelance Writer", "Full-Time Writer", "SEO Agency", "TheStacc AI Agents"],
    [
        ["Monthly Cost", "INR 2-5K/article", "INR 55-70K", "INR 25-50K", "INR 7,500"],
        ["Articles/Month", "5-8", "10-12", "8-12", "30"],
        ["Annual Cost (30/mo)", "INR 7-18L", "INR 6.6-8.4L", "INR 3-6L", "INR 90,000"],
        ["Cost Per Article", "INR 2-5K", "INR 5-6K", "INR 3-5K", "INR 250"],
        ["Keyword Research", "Not included", "Manual", "Included", "Programmatic"],
        ["Schema Markup", "Never", "Rarely", "Sometimes", "Every article"],
        ["Industry Expertise", "General", "3-6mo ramp", "Generalist", "Built-in CRE corpus"],
        ["Scalability", "Find more writers", "Hire another", "Pay more", "Same cost"],
    ],
    col_widths=[1.3, 1.3, 1.3, 1.3, 1.4],
)

doc.add_heading("5.2 Google Ads vs. Content SEO", level=2)

add_table(
    ["", "Google Ads", "Content SEO (TheStacc)"],
    [
        ["Month 1 Leads", "Immediate", "Near zero (building foundation)"],
        ["Month 12 Leads", "Same (if still paying)", "5,000+ organic sessions (free)"],
        ["After You Stop Paying", "Zero instantly", "Keeps ranking for years"],
        ["Annual Spend for 5K Sessions", "INR 30-60L+", "INR 90,000"],
        ["Asset Ownership", "Nothing (rented traffic)", "You own 150+ articles"],
    ],
    col_widths=[2.2, 2.2, 2.2],
)

add_rich_para([
    ("Bottom line: ", True, False, GREEN),
    ("Google Ads is a treadmill -- you pay every month for the same traffic. Content SEO "
     "is an asset -- the articles you publish this year keep ranking and generating leads "
     "for years to come, at zero incremental cost.", False),
], space_after=12)

doc.add_heading("5.3 What Makes Our AI Agents Different", level=2)

add_bullet(
    " Our agents crawl top-ranking pages for each target keyword, extract structure "
    "and topic coverage, and identify content gaps. This ensures every article is built "
    "to compete with what currently ranks.",
    bold_prefix="Programmatic Keyword Research & Competitor Analysis:"
)
add_bullet(
    " Our system references a corpus of 1,000+ ranking CRE and business advisory pages "
    "to understand what Google rewards: technical depth, regulatory references, market data, "
    "local specificity. This is retrieval-augmented generation, not a generic fine-tuned model.",
    bold_prefix="Industry Reference Corpus:"
)
add_bullet(
    " Every article goes through: generation > revision > expansion > QA validation "
    "(checks schema, links, word count, heading hierarchy, banned claims). Multiple "
    "automated quality gates before any article is published.",
    bold_prefix="Multi-Pass Quality Pipeline:"
)
add_bullet(
    " Founded by Sid Gangal, founder of The Solar Labs (now Arka 360), acquired in a "
    "multi-million dollar deal. Built by someone who understands Indian commercial markets "
    "and the nuances of B2B advisory content.",
    bold_prefix="Founded by an Industry Veteran:"
)
add_bullet(
    " Our pipeline checks every new article against existing content using semantic "
    "similarity (token Jaccard). GSC monitoring flags any keyword cannibalization signals. "
    "No wasted content, no competing with your own pages.",
    bold_prefix="Built-in Cannibalization Detection:"
)

doc.add_heading("5.4 What 30 Articles Per Month Looks Like", level=2)

add_table(
    ["Content Type", "Qty", "Avg Words", "Examples"],
    [
        ["GCC & Advisory Guides", "6-8", "1,500-2,500", "\"Setting Up a GCC in Bangalore: Complete Guide\""],
        ["City/Location Pages", "8-10", "1,200-1,500", "\"Office Space in Whitefield\", \"Warehouse Rent Peenya\""],
        ["Buying/Comparison", "4-5", "1,500-2,000", "\"Login Realty vs. Vestian\", \"Best IT Parks 2026\""],
        ["Technical/Glossary", "4-5", "800-1,200", "\"What Is Tenant Representation?\", \"NNN Lease Explained\""],
        ["Market Reports", "3-4", "1,000-1,500", "\"Bangalore CRE Market Q1 2026\", \"GCC Trends India\""],
        ["Content Refreshes", "2-3", "Varies", "Update existing blog posts with new data"],
    ],
    col_widths=[1.5, 0.6, 1.0, 3.5],
)

add_rich_para([
    ("Ramp-up schedule: ", True),
    ("15 articles in Month 1, 20 in Month 2, 30 from Month 3 onwards. This gradual "
     "ramp avoids velocity spikes that could trigger algorithmic scrutiny.", False),
], space_after=12)

doc.add_heading("5.5 Quality Safeguards & Google Compliance", level=2)

add_bullet(
    " Schema fields, internal link counts, word count, heading hierarchy, and banned "
    "claims checked programmatically before publication.",
    bold_prefix="Automated QA Validation:"
)
add_bullet(
    " 15 > 20 > 30 articles/month avoids sudden indexing spikes.",
    bold_prefix="Gradual Ramp-Up Schedule:"
)
add_bullet(
    " Weekly checks for manual actions, algorithmic signals, and indexing issues.",
    bold_prefix="GSC Monitoring:"
)
add_bullet(
    " 2-3 existing articles refreshed monthly with updated data and regulatory changes.",
    bold_prefix="Content Lifecycle Management:"
)
add_bullet(
    " Google's February 2023 guidance: AI-generated content is acceptable when it is "
    "helpful, reliable, and people-first. Our multi-pass pipeline ensures every article "
    "meets this standard.",
    bold_prefix="Google's Position on AI Content:"
)

doc.add_heading("5.6 E-E-A-T Compliance: Expert Input Workflow", level=2)

doc.add_paragraph(
    "Google's E-E-A-T framework (Experience, Expertise, Authoritativeness, Trustworthiness) "
    "is especially critical for commercial real estate advisory content. We address this "
    "directly with a structured expert input workflow:"
)
add_bullet(
    " Every article is published under Mr. K.P. Shetty's byline or a named Login Realty "
    "advisor. Author schema (Person) with credentials is injected into every article's JSON-LD.",
    bold_prefix="Named Author Bylines:"
)
add_bullet(
    " Each month, Login Realty provides 30-45 minutes of structured input (via a simple "
    "form or brief call). This feeds unique market insights, deal anecdotes, and expert "
    "perspectives into the content pipeline. These details cannot be fabricated and are what "
    "separate authoritative content from generic AI output.",
    bold_prefix="Expert Input Loop (30 min/month):"
)
add_bullet(
    " Articles reference actual Bangalore market data, specific localities, regulatory "
    "details (RERA, stamp duty rates, GST implications), and GCC-specific operational "
    "knowledge that only a practising advisory firm would have.",
    bold_prefix="Market-Specific Depth:"
)
add_bullet(
    " Before the first article is published, we deliver 3 sample articles on GCC advisory "
    "topics for Login Realty's review and approval. This ensures the voice, depth, and "
    "quality meet Mr. K.P. Shetty's standards before scaling.",
    bold_prefix="Quality Gate: Pre-Launch Sample Review:"
)

doc.add_heading("5.7 How Is INR 7,500/mo Even Possible?", level=2)

doc.add_paragraph(
    "A content writer's cost is their salary -- fixed, regardless of output. Our cost is "
    "compute -- near-zero marginal cost per additional article. The R&D investment (pipeline "
    "development, reference corpus, QA systems) is already spent. The marginal cost of producing "
    "one more article for Login Realty is near zero. We pass that economics advantage directly "
    "to our clients."
)

doc.add_heading("5.8 Monthly Output: Side-by-Side", level=2)

add_table(
    ["Metric", "Content Writer", "TheStacc", "Advantage"],
    [
        ["Articles published", "10-12", "30", "3x"],
        ["Words produced", "15-18K", "45K+", "3x"],
        ["Keywords targeted", "10-15", "90+", "6-9x"],
        ["Schema markup", "Rarely", "Every article", "Rich results"],
        ["Internal links/article", "0-2", "4-6", "Better architecture"],
        ["QA validation", "Self-review", "Automated 4-pass", "Consistency"],
        ["Cannibalization check", "Never", "Automatic", "No waste"],
        ["Monthly cost", "INR 55-70K", "INR 7,500", "7-9x cheaper"],
        ["Cost per article", "INR 5-6K", "INR 250", "20-24x cheaper"],
    ],
    col_widths=[1.8, 1.5, 1.5, 1.5],
)

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 6: PRICING & PACKAGES
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("6. Pricing & Packages", level=1)

doc.add_heading("6.1 Module Pricing", level=2)

add_table(
    ["Module", "Standard Price", "Your Price", "Savings"],
    [
        ["Content SEO (30 articles/mo)", "INR 9,000/mo", "INR 5,000/mo (INR 60K/yr)", "~45%"],
        ["Local SEO (GBP Optimisation)", "INR 4,500/mo", "INR 2,500/mo (INR 30K/yr)", "~45%"],
        ["Scalar Plan (Programmatic)", "Custom", "Per brand, per month", "--"],
    ],
    col_widths=[2.2, 1.5, 2.0, 1.0],
)

doc.add_heading("6.2 Recommended Package: Growth", level=2)

add_table(
    ["", "Starter", "Growth (Recommended)"],
    [
        ["Content SEO (30 articles/mo)", "Included", "Included"],
        ["Local SEO (GBP Optimisation)", "--", "Included"],
        ["Monthly Price", "INR 5,000", "INR 7,500"],
        ["Annual Price", "INR 60,000", "INR 90,000"],
        ["Billing", "Annual", "Annual"],
    ],
    col_widths=[2.5, 1.8, 2.3],
)

# Green recommendation callout
add_rich_para([
    ("Our recommendation: ", True, False, GREEN),
    ("Growth plan at INR 90,000/year (INR 7,500/month). Login Realty's physical presence "
     "in Bangalore makes GBP optimisation a high-ROI addition -- \"commercial real estate "
     "near me\" searches trigger Map Pack results. The Scalar plan is available as a Phase 2 "
     "upgrade once content velocity proves ROI and Login Realty wants to expand into "
     "programmatic city/location pages across multiple Indian metros.", False),
], space_after=12)

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 7: WHAT TO EXPECT
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("7. What to Expect", level=1)

doc.add_heading("Months 1-3: Foundation & Velocity", level=2)
doc.add_paragraph(
    "Technical fixes are deployed in the first two weeks. Content production ramps from 15 to "
    "30 articles per month. Google begins indexing new pages. You will see new pages appearing "
    "in Google Search Console within 2-4 weeks of publication. Impressions will grow before "
    "clicks -- this is normal. GBP listing is fully optimised and generating local visibility."
)

doc.add_heading("Months 3-6: Traction & Rankings", level=2)
doc.add_paragraph(
    "With 65-90+ articles indexed, Login Realty starts appearing in search results for target "
    "keywords. Organic sessions increase 3-5x from baseline. GCC-specific content begins ranking "
    "in the top 20 for low-competition clusters. The content library becomes a genuine competitive "
    "advantage. Monthly reports show clear upward trends in impressions, clicks, and keyword positions."
)

doc.add_heading("Months 6-12: Compounding Returns", level=2)
doc.add_paragraph(
    "With 150-300+ articles, Login Realty has content depth comparable to Address Advisors and "
    "The Guardians. Organic sessions reach 5,000+ per month. High-value keywords (GCC, warehouse, "
    "lease advisory) consistently rank in the top 10-20. The content asset generates leads without "
    "ongoing ad spend. This is the point to evaluate the Scalar plan for programmatic expansion into "
    "multi-city coverage."
)

doc.add_heading("Milestone Checkpoints", level=2)

add_table(
    ["Checkpoint", "What You Should See", "How We Measure"],
    [
        ["Month 1", "15 articles indexed, tech fixes deployed, GA4 baseline established",
         "GSC indexed count, GA4 sessions"],
        ["Month 2", "35+ articles indexed, first keywords appearing in GSC impressions",
         "GSC impressions per query"],
        ["Month 3", "65+ articles, 20+ keywords top 50, organic sessions up 50-150%",
         "GSC avg position, GA4 organic"],
        ["Month 6", "150+ articles, 50+ keywords top 20, 2-5K monthly organic sessions",
         "GSC clicks, GA4 organic traffic"],
        ["Month 12", "300+ articles, 200+ keywords top 20, 5,000+ monthly sessions",
         "GSC total clicks, GA4 goal completions"],
    ],
    col_widths=[1.0, 3.0, 2.5],
)

add_rich_para([
    ("Note: ", True, False, GRAY),
    ("These are directional benchmarks, not guarantees. Organic SEO results depend on "
     "Google's algorithms, competitor activity, and content quality. We provide monthly "
     "reports against these milestones so progress is always visible.", False, True, GRAY),
], space_after=12)

doc.add_heading("7.1 Conversion Layer: From Traffic to Qualified Leads", level=2)

doc.add_paragraph(
    "Login Realty does not need 5,000 visitors. Login Realty needs 5-10 qualified GCC or "
    "commercial leasing prospects per month. Here is how the content strategy connects "
    "to actual deal flow:"
)
add_bullet(
    " High-value downloadables: \"GCC Setup Cost Calculator for India\", \"Bangalore Commercial "
    "Real Estate Market Report Q1 2026\". Gated behind a simple form (name + email + company). "
    "These attract exactly the CFOs and heads of real estate who are Login Realty's target audience.",
    bold_prefix="Lead Magnets on Key Articles:"
)
add_bullet(
    " Every blog post ends with a contextual CTA: GCC articles link to GCC advisory consultation, "
    "warehouse articles link to warehouse search. No generic \"contact us\" -- specific, relevant next steps.",
    bold_prefix="Article-Specific CTAs:"
)
add_bullet(
    " At 5,000 sessions/month and a 1% conversion rate (conservative for B2B CRE), that is "
    "50 form fills/month. At a 20% qualification rate, that is 10 qualified leads/month. "
    "Each GCC advisory engagement is worth INR 10-50 lakh+ in fees. The INR 90,000/year "
    "investment pays for itself with a single converted lead.",
    bold_prefix="Projected Conversion Funnel:"
)

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 8: IMPLEMENTATION ROADMAP
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("8. Implementation Roadmap", level=1)

doc.add_heading("Phase 1: Growth Plan Launch (Months 1-3)", level=2)
add_bullet(" Connect TheStacc content pipeline to Login Realty's Next.js blog CMS",
           bold_prefix="Platform Integration:")
add_bullet(" Comprehensive keyword gap analysis across all 12 clusters. 30-day content "
           "calendar with specific titles, target keywords, and word counts.",
           bold_prefix="Keyword Research & Calendar:")
add_bullet(" Login Realty's dev team implements P0/P1 fixes: schema markup, title corrections, "
           "zombie URL redirect, alt text, GTM installation. TheStacc provides the exact "
           "specifications; dev team executes.",
           bold_prefix="Technical Fixes (Parallel):")
add_bullet(" Full GBP listing setup: photos, services, hours, service areas, initial posts.",
           bold_prefix="GBP Setup:")
add_bullet(" 15 articles Month 1, 20 Month 2, 30 from Month 3. Each article includes "
           "schema, internal links, and keyword optimisation.",
           bold_prefix="Content Ramp-Up:")
add_bullet(" Monthly performance reports: indexed pages, impressions, clicks, keyword "
           "positions, GBP metrics.",
           bold_prefix="Reporting:")

doc.add_heading("Phase 2: Scale & Optimise (Months 4-12)", level=2)
add_bullet(" Evaluate Scalar plan for programmatic city/location page generation "
           "across Bangalore localities and expansion to Hyderabad, Chennai, Mumbai.",
           bold_prefix="Scalar Plan Upgrade (Optional):")
add_bullet(" 100+ location pages: \"Office Space in [Area]\" for every major commercial "
           "hub in Bangalore.",
           bold_prefix="Location Page Generation:")
add_bullet(" \"Login Realty vs. Vestian\", \"Best Property Management Companies in Bangalore\", "
           "comparison and alternative content.",
           bold_prefix="Comparison Content:")
add_bullet(" 2-3 existing articles updated monthly with new market data, regulatory "
           "changes, and performance insights.",
           bold_prefix="Content Refreshes (10-15% of output):")
add_bullet(" Leverage Login Realty's 700+ client base, industry partnerships, and "
           "Mr. K.P. Shetty's thought leadership for natural link acquisition.",
           bold_prefix="Off-Page SEO & Link Building:")
add_bullet(" Every 3 months: full strategy review, keyword portfolio update, "
           "competitive landscape check, and roadmap adjustment.",
           bold_prefix="Quarterly Strategy Review:")

add_divider()


# ═══════════════════════════════════════════════════════════════════
# SECTION 9: NEXT STEPS
# ═══════════════════════════════════════════════════════════════════
doc.add_heading("9. Next Steps", level=1)

doc.add_paragraph(
    "To begin, Login Realty can make the annual payment for the Growth plan (INR 90,000) "
    "via bank transfer. Once payment is received, we schedule an onboarding call within "
    "48 hours to connect your blog CMS, align on content priorities, and deliver the first "
    "30-day content calendar."
)

add_rich_para([
    ("Try before you commit: ", True, False, GREEN),
    ("We will deliver 3 sample articles on GCC advisory topics -- free of charge -- "
     "before Login Realty makes any payment decision. If the quality does not meet "
     "Mr. K.P. Shetty's standards, there is no obligation to proceed. We are confident "
     "the content will speak for itself.", False),
], space_after=12)

doc.add_heading("Company Details", level=3)
doc.add_paragraph("Solartrek Ventures LLP")
doc.add_paragraph("GSTIN: 29AAXFS1976C1ZG")
doc.add_paragraph("ICICI Bank | Current Account")
doc.add_paragraph("Account No: 277705500242")
doc.add_paragraph("IFSC: ICIC0002777")
doc.add_paragraph("Branch: Koramangala, Bangalore")

add_rich_para([
    ("Once we receive payment: ", True, False, GREEN),
    ("(1) Onboarding call within 48 hours. (2) Content calendar delivered within 5 business "
     "days. (3) First batch of 15 articles live within 2 weeks. (4) Technical fix specifications "
     "delivered to your dev team on day one.", False),
], space_after=24)

add_divider()

# ─── FOOTER ──────────────────────────────────────────────────────
add_para("TheStacc -- SEO That Runs", bold=True, size=14,
         alignment=WD_ALIGN_PARAGRAPH.CENTER, color=DARK, space_before=24)
add_para("thestacc.com", size=11, alignment=WD_ALIGN_PARAGRAPH.CENTER, color=ACCENT)
add_para("Let's turn Login Realty's expertise into organic traffic.", italic=True,
         size=11, alignment=WD_ALIGN_PARAGRAPH.CENTER, color=GRAY, space_after=24)


# ═══════════════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════════════
output_path = "SEO & AI Search Proposal for Login Realty.docx"
doc.save(output_path)
print(f"Proposal saved: {output_path}")
