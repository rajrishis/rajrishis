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
        "Staff Software Engineer  ·  Full-Stack & Distributed Systems  ·  Kafka / APIs / Cloud Reliability"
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
        "Software engineer with 7+ years of hands-on full-stack and backend development, owning "
        "design, build, test, and production operations for scalable business systems. Strong computer "
        "science foundation (data structures, algorithms, OOP, design patterns) with deep experience in "
        "Java, Spring Boot, REST APIs, SQL, and event-driven architectures. Proven delivery of "
        "high-throughput Apache Kafka pipelines, microservices, and front-end applications, with "
        "SRE-minded reliability work: observability (Prometheus, Grafana, distributed tracing), "
        "latency/error SLOs, consumer lag, and 99.9% production reliability. Collaborates across "
        "product, operations, and stakeholders to turn requirements into automated, maintainable tools "
        "and services for e-commerce, digital banking, IAM, and financial platforms.",
        size=10.5,
        after=2,
    )

    # --- Skills ---
    heading(doc, "Technical Skills")
    skill_line(
        doc,
        "Languages & CS",
        "Java (expert), SQL; OOP, collections, multithreading, exception handling, data structures, algorithms, design patterns",
    )
    skill_line(
        doc,
        "Full-stack",
        "HTML, CSS, JavaScript; Angular (micro-frontends); REST APIs, JSON, XML, SOAP; VS Code / IntelliJ; UI aligned to product UX",
    )
    skill_line(
        doc,
        "Backend & APIs",
        "Spring Boot, Spring MVC, Spring Core, Spring Data JPA / Hibernate, JDBC; API design, integration, and consumption",
    )
    skill_line(
        doc,
        "Streaming & data",
        "Apache Kafka (consumer groups, partitions, concurrency, guaranteed delivery, lag); SQL Server; relational data modeling",
    )
    skill_line(
        doc,
        "Cloud, Linux & SRE",
        "Docker, Kubernetes, Pivotal Cloud Foundry (PCF); Linux production environments (CPU, memory, storage, networking); IAM / access control; Jenkins, Bamboo, Git, Bitbucket",
    )
    skill_line(
        doc,
        "Observability",
        "Prometheus, Grafana, Micrometer (p50/p95/p99 latency, throughput, error rates), structured logging, correlation IDs, distributed tracing",
    )
    skill_line(
        doc,
        "Quality & delivery",
        "Agile / SDLC; Selenium, Cucumber, REST Assured; code reviews, coding standards; JIRA; ISTQB-aligned testing practices",
    )
    skill_line(
        doc,
        "Domains",
        "Marketplace fulfillment, digital banking, identity & access management (Keycloak, RBAC, IDP integration), equity / stock plan services",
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
        "End-to-end ownership of REST APIs and event-driven services (Spring Boot) orchestrating order acknowledgment, "
        "shipment tracking, and inventory reconciliation across Seller Online Center (SOLC), internal services (SFF), "
        "and Fulfillment Management System (FMS).",
        size=10,
        after=2,
        italic=True,
    )
    bullet(
        doc,
        " Designed, developed, tested, and deployed a Kafka consumer pipeline with dedicated consumer groups for "
        "purchase orders, shipment updates, and FMS reconciliation, with guaranteed delivery under peak promotional load.",
    )
    bullet(
        doc,
        " Built multi-threaded Kafka consumers with configurable concurrency and partition assignment to scale "
        "throughput while protecting latency — Big Data / streaming reliability work across high-volume order events.",
    )
    bullet(
        doc,
        " Implemented inventory quantity validation and automated reconciliation to detect and resolve discrepancies "
        "between internal tracking and FMS snapshots, reducing manual ops toil.",
    )
    bullet(
        doc,
        " Owned SRE-style observability: Prometheus + Grafana + Micrometer metrics for consumer lag, processing rate, "
        "error rate, and p50/p95/p99 latency; structured logs with correlation IDs for order-level tracing.",
    )
    bullet(
        doc,
        " Delivered real-time Grafana dashboards for system health and business KPIs (acknowledgment rate, shipment "
        "confirmation latency, inventory sync accuracy) used by engineering and operations.",
    )
    bullet(
        doc,
        " Designed and consumed REST APIs (JSON) to integrate SOLC, SFF, and FMS; production systems targeting "
        "99.9% reliability for high-volume transactional flows.",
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
        " Led go-live support across environments, troubleshooting Linux/runtime issues (deployments, services, "
        "defects) and mentoring interns; mapped client requirements into technical designs and API documentation.",
    )
    bullet(
        doc,
        " Supported full SDLC — requirements, functional/technical specs, coding, testing, and stakeholder "
        "communication — including schedule, quality, and delivery coordination.",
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
        "End-to-end ownership  ·  API design & integration  ·  Event-driven / Kafka reliability  ·  "
        "Observability-first operations  ·  Full-stack delivery (UI + services)  ·  Cross-functional "
        "communication  ·  Mentoring  ·  Production incident resolution",
        size=10.5,
        after=0,
    )

    doc.save(OUTPUT)
    print(f"Wrote {OUTPUT}")


if __name__ == "__main__":
    build()
