#!/usr/bin/env python3
"""Generate Rajrishi Sharma's Staff Software Engineer resume (DOCX)."""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor, Twips


OUTPUT = Path(__file__).parent / "Rajrishi_Sharma_Staff_Software_Engineer_Resume.docx"

NAVY = RGBColor(0x1B, 0x3A, 0x5F)
ACCENT = RGBColor(0x2C, 0x5F, 0x8A)
BODY = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x44, 0x44, 0x44)


def set_run_font(run, name="Calibri", size=11, bold=False, italic=False, color=BODY):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def set_paragraph_spacing(p, before=0, after=0, line=240, exact=False):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = Pt(line / 20) if exact else None
    if not exact:
        pf.line_spacing = line / 240


def add_bottom_border(paragraph, color="1B3A5F", size="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def heading(doc, text):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=10, after=3, line=220)
    run = p.add_run(text.upper())
    set_run_font(run, size=11.5, bold=True, color=NAVY)
    add_bottom_border(p)
    return p


def bullet(doc, text, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    set_paragraph_spacing(p, before=0, after=2, line=216)
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    if bold_lead:
        r = p.add_run(bold_lead)
        set_run_font(r, size=10.5, bold=True)
        r = p.add_run(text)
        set_run_font(r, size=10.5)
    else:
        r = p.add_run(text)
        set_run_font(r, size=10.5)
    return p


def body_para(doc, text, size=10.5, after=4, italic=False):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=0, after=after, line=220)
    r = p.add_run(text)
    set_run_font(r, size=size, italic=italic, color=BODY)
    return p


def job_header(doc, title, company, location, dates):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=8, after=0, line=220)
    tab_stops = p.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Inches(7.1), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run(title)
    set_run_font(r, size=11, bold=True, color=NAVY)
    r = p.add_run("  |  ")
    set_run_font(r, size=11, color=MUTED)
    r = p.add_run(f"{company}, {location}")
    set_run_font(r, size=11, italic=True, color=BODY)
    r = p.add_run("\t" + dates)
    set_run_font(r, size=10.5, color=MUTED)

    # keep dates on the same line via right tab
    return p


def skill_line(doc, label, value):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=0, after=1, line=210)
    r = p.add_run(label + ": ")
    set_run_font(r, size=10.5, bold=True, color=NAVY)
    r = p.add_run(value)
    set_run_font(r, size=10.5)
    return p


def build():
    doc = Document()

    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)

    # --- Header ---
    name = doc.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(name, before=0, after=0, line=240)
    r = name.add_run("RAJRISHI SHARMA")
    set_run_font(r, size=20, bold=True, color=NAVY)

    target = doc.add_paragraph()
    target.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(target, before=1, after=2, line=200)
    r = target.add_run(
        "Staff Software Engineer  ·  Full-Stack  ·  GenAI / LangGraph  ·  Kafka & Cloud Reliability"
    )
    set_run_font(r, size=11, bold=True, color=ACCENT)

    contact = doc.add_paragraph()
    contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(contact, before=0, after=2, line=200)
    r = contact.add_run(
        "+91-7000854978  ·  rajrishisharma3@gmail.com  ·  Bangalore, India  ·  Hybrid"
    )
    set_run_font(r, size=10.5, color=MUTED)

    # --- Summary ---
    heading(doc, "Professional Summary")
    body_para(
        doc,
        "Software engineer with 7+ years of hands-on full-stack development, owning design, build, test, "
        "and production operations. Strong CS fundamentals with Java, Python, Spring Boot, React, REST APIs, "
        "and SQL. Builds high-throughput Kafka pipelines and production GenAI platforms (LangGraph multi-agent "
        "workflows, MCP tool servers) that automate support and incident investigation. SRE-minded reliability: "
        "Prometheus, Grafana, OpenTelemetry, 99.9% transactional reliability. Partners across teams to turn "
        "requirements into tools and services for e-commerce, banking, IAM, and financial platforms.",
        size=10.5,
        after=2,
    )

    # --- Skills ---
    heading(doc, "Technical Skills")
    skill_line(
        doc,
        "Languages & CS",
        "Java, Python, SQL, TypeScript/JavaScript; OOP, multithreading, data structures, algorithms, design patterns",
    )
    skill_line(
        doc,
        "Full-stack",
        "React, HTML, CSS, JavaScript; Angular (micro-frontends); REST APIs, JSON, XML; SSE; VS Code / IntelliJ",
    )
    skill_line(
        doc,
        "Backend & APIs",
        "Spring Boot, Spring MVC, Spring Data JPA / Hibernate; Python/Starlette; API design, integration, and consumption",
    )
    skill_line(
        doc,
        "GenAI & ML tooling",
        "LLMs, LangGraph (stateful graphs, ReAct), multi-agent orchestration, MCP tool servers, human-in-the-loop workflows",
    )
    skill_line(
        doc,
        "Streaming & data",
        "Apache Kafka (consumer groups, partitions, concurrency, lag); SQL Server, Azure SQL, BigQuery",
    )
    skill_line(
        doc,
        "Cloud, Linux & SRE",
        "Kubernetes (WCNP), Docker, PCF; Linux (CPU, memory, storage, networking); IAM/OAuth/ACLs; Jenkins, Bamboo, Git",
    )
    skill_line(
        doc,
        "Observability",
        "Prometheus, Grafana, Micrometer, OpenTelemetry, structured logging, correlation IDs",
    )
    skill_line(
        doc,
        "Quality & delivery",
        "Agile / SDLC; Selenium, Cucumber, REST Assured; code reviews, coding standards; JIRA; ISTQB-aligned testing practices",
    )
    skill_line(
        doc,
        "Domains",
        "Marketplace fulfillment, digital banking, IAM (Keycloak, RBAC), L2 support / incident automation, equity services",
    )

    # --- Experience ---
    heading(doc, "Professional Experience")

    job_header(
        doc,
        "Software Engineer III",
        "Walmart",
        "Bangalore",
        "May 2025 – Present",
    )
    body_para(
        doc,
        "Ship With Walmart — Seller fulfillment platform integrating Walmart marketplace with third-party sellers. "
        "REST APIs and event-driven Spring Boot services for order acknowledgment, shipment tracking, and inventory "
        "reconciliation across SOLC, SFF, and FMS.",
        size=10,
        after=2,
        italic=True,
    )
    bullet(
        doc,
        " Built Kafka consumer pipelines (dedicated groups, configurable concurrency, partition assignment) for "
        "purchase orders, shipments, and FMS reconciliation with guaranteed delivery under promotional peak load.",
    )
    bullet(
        doc,
        " Implemented inventory validation/reconciliation and REST APIs (JSON) across SOLC, SFF, and FMS; production "
        "flows targeting 99.9% reliability.",
    )
    bullet(
        doc,
        " Owned observability: Prometheus, Grafana, Micrometer (consumer lag, error rate, p50/p95/p99), correlation-ID "
        "logs, and KPI dashboards for acknowledgment rate and shipment latency.",
    )
    body_para(
        doc,
        "Astra AI (CBT-India) — Production multi-agent GenAI platform (Kubernetes pilot) automating L2 ticket triage "
        "and production alert investigation for engineering teams.",
        size=10,
        after=2,
        italic=True,
    )
    bullet(
        doc,
        " Designed Python/Starlette orchestrator and LangGraph agents (ticket triage + ReAct log investigation) that "
        "cut manual log/dashboard/ticket digging from ~30 minutes to seconds–minutes; circuit-breakers and retries "
        "on agent calls; Redis checkpointing for conversation memory.",
    )
    bullet(
        doc,
        " Built an MCP tool-server as the gated gateway to SWW shipment/billing data (Azure SQL, BigQuery) with OAuth "
        "and per-tool ACLs; structured RCAs and GitHub fix-proposal PRs only after human approval.",
    )
    bullet(
        doc,
        " Shipped a React/TypeScript UI with SSE streaming of agent reasoning and HITL approvals; Prometheus and "
        "OpenTelemetry across services; A2A registry so other teams onboard specialist agents via config.",
    )

    job_header(
        doc,
        "Senior Backend Engineer",
        "Techolution",
        "Hyderabad",
        "Sep 2024 – Apr 2025",
    )
    body_para(
        doc,
        "Juice — Digital banking for Mauritius Commercial Bank (MCB). Mobile-facing product (iOS/Android) on a "
        "microservices backend (Backbase), delivering secure customer journeys and banking APIs.",
        size=10,
        after=2,
        italic=True,
    )
    bullet(
        doc,
        " Developed and integrated scalable Java/Spring microservices and APIs into the Backbase platform, "
        "translating MCB business requirements into production banking capabilities.",
    )
    bullet(
        doc,
        " Partnered with product and bank stakeholders on requirements, documentation, and iterative delivery; "
        "set coding standards and ran code reviews to keep a high-quality, regulated codebase.",
    )
    bullet(
        doc,
        " Implemented application performance monitoring and post-deployment support; optimized operations and "
        "resolved production issues while meeting banking security and data-protection standards.",
    )

    job_header(
        doc,
        "Senior Software Engineer",
        "Rakuten Symphony",
        "Indore",
        "Sep 2022 – Aug 2024",
    )
    body_para(
        doc,
        "User Control (Keycloak) — Identity and Access Management with RBAC. Full-stack microservices on Java, "
        "Spring Boot, and Spring Data JPA, plus Angular micro-frontends.",
        size=10,
        after=2,
        italic=True,
    )
    bullet(
        doc,
        " Built modern web UIs (Angular 2+, HTML, CSS, JavaScript) and Spring Boot REST APIs for role-based "
        "access, owning API contracts, UI, and backend services end to end.",
    )
    bullet(
        doc,
        " Applied IAM principles: Keycloak integration with other identity providers, secure access control, "
        "and alignment with identity/security practices used in cloud platforms.",
    )
    bullet(
        doc,
        " Led go-live support, mentored interns, and owned SDLC from requirements and API/UI design through testing "
        "and stakeholder delivery.",
    )

    job_header(
        doc,
        "Software Engineer",
        "Mphasis Ltd.",
        "Bengaluru",
        "Jun 2019 – Sep 2022",
    )
    body_para(
        doc,
        "Stock Plan Services — Employee equity awards platform (view and exercise stocks/awards). Microservices "
        "with Java, Spring Boot, and Spring Data JPA for financial clients.",
        size=10,
        after=2,
        italic=True,
    )
    bullet(
        doc,
        " Delivered REST APIs with Spring Boot, Spring Data JPA/Hibernate, and SQL for mission-critical financial "
        "workflows, including a messaging service for Equity Award Center and a reporting API for SPS Nextgen.",
    )
    bullet(
        doc,
        " Automated day-to-day test execution with Selenium, Cucumber, and REST Assured, reducing manual "
        "regression effort and improving confidence in API and UI scenarios.",
    )
    bullet(
        doc,
        " Shipped with zero critical production defects; supported UAT and production, trained new engineers, "
        "and ran knowledge-transfer sessions.",
    )

    # --- Education ---
    heading(doc, "Education")
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=4, after=0, line=220)
    tab_stops = p.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Inches(7.1), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run("B.E., Computer Science & Engineering")
    set_run_font(r, size=11, bold=True, color=NAVY)
    r = p.add_run("\t2019")
    set_run_font(r, size=10.5, color=MUTED)
    body_para(
        doc,
        "Technocrats Institute of Technology (Excellence), Bhopal, M.P.  ·  CGPA 7.88",
        size=10.5,
        after=2,
    )

    # --- Awards ---
    heading(doc, "Awards & Distinctions")
    bullet(doc, " Team Award (2023) for effective project contribution.")
    bullet(
        doc,
        " Star Performer of the Project (2019, client award) for successful front-to-back application transformation.",
    )
    bullet(
        doc,
        " Smart India Hackathon 2018 — presented a solution to the Ministry of Women & Child Welfare.",
    )

    # --- Core strengths (compact, JD-aligned, no empty competency fluff) ---
    heading(doc, "Selected Strengths")
    body_para(
        doc,
        "End-to-end ownership  ·  GenAI / multi-agent systems  ·  API & MCP integration  ·  Kafka reliability  ·  "
        "Observability  ·  Full-stack (React + services)  ·  Cross-functional communication  ·  Mentoring",
        size=10.5,
        after=0,
    )

    doc.save(OUTPUT)
    print(f"Wrote {OUTPUT}")


if __name__ == "__main__":
    build()
