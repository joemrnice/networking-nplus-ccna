#!/usr/bin/env python3
"""
generate_tutorial.py
Generates Complete_Networking_Mastery_Tutorial.docx
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import datetime
import os
import sys

_DEFAULT_OUTPUT = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "Complete_Networking_Mastery_Tutorial.docx",
)
OUTPUT_PATH = sys.argv[1] if len(sys.argv) > 1 else _DEFAULT_OUTPUT
FONT_BODY = "Calibri"
FONT_CODE = "Courier New"

C_H1    = RGBColor(0x1F, 0x4E, 0x79)
C_H2    = RGBColor(0x2E, 0x75, 0xB6)
C_H3    = RGBColor(0x2E, 0x86, 0xAB)
C_BLACK = RGBColor(0x00, 0x00, 0x00)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

SHD_GRAY   = "D9D9D9"
SHD_YELLOW = "FFF2CC"
SHD_GREEN  = "E2EFDA"
SHD_BLUE   = "DEEAF1"
SHD_ORANGE = "FCE4D6"
SHD_PURPLE = "EAE0F0"
SHD_DARK   = "1F4E79"

_ch = [0, 0, 0]

# ── XML Helpers ──────────────────────────────────────────────

def set_shading(obj, fill_hex, val="clear"):
    if hasattr(obj, '_tc'):
        tc = obj._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), val)
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), fill_hex)
        tcPr.append(shd)
    else:
        pPr = obj._p.get_or_add_pPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), val)
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), fill_hex)
        pPr.append(shd)

def set_line_spacing(para, spacing=1.15):
    pPr = para._p.get_or_add_pPr()
    existing = pPr.findall(qn('w:spacing'))
    for e in existing:
        pPr.remove(e)
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:line'), str(int(spacing * 240)))
    sp.set(qn('w:lineRule'), 'auto')
    pPr.append(sp)

def add_page_number_to_para(para):
    r1 = para.add_run("Page ")
    r1.font.name = FONT_BODY
    r1.font.size = Pt(9)
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.text = ' PAGE '
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    r1._r.append(fldChar1)
    r1._r.append(instrText)
    r1._r.append(fldChar2)

# ── Document Helpers ─────────────────────────────────────────

def setup_document(doc):
    style = doc.styles['Normal']
    style.font.name = FONT_BODY
    style.font.size = Pt(11)
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1.25)
        section.right_margin = Inches(1.25)

def setup_footer(doc):
    for section in doc.sections:
        footer = section.footer
        if footer.paragraphs:
            para = footer.paragraphs[0]
        else:
            para = footer.add_paragraph()
        for run in para.runs:
            run.text = ""
        para.clear()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = para.add_run("© 2026 – For personal and educational use only    |    ")
        r.font.name = FONT_BODY
        r.font.size = Pt(9)
        add_page_number_to_para(para)

def add_h1(doc, text):
    global _ch
    _ch[0] += 1; _ch[1] = 0; _ch[2] = 0
    label = "Chapter {}: {}".format(_ch[0], text)
    p = doc.add_paragraph()
    p.style = doc.styles['Heading 1']
    run = p.add_run(label)
    run.font.name = FONT_BODY
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = C_H1
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(6)
    set_line_spacing(p)
    return p

def add_h1_raw(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles['Heading 1']
    run = p.add_run(text)
    run.font.name = FONT_BODY
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = C_H1
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(6)
    set_line_spacing(p)
    return p

def add_h2(doc, text):
    global _ch
    _ch[1] += 1; _ch[2] = 0
    label = "{}.{}  {}".format(_ch[0], _ch[1], text)
    p = doc.add_paragraph()
    p.style = doc.styles['Heading 2']
    run = p.add_run(label)
    run.font.name = FONT_BODY
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = C_H2
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    set_line_spacing(p)
    return p

def add_h2_raw(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles['Heading 2']
    run = p.add_run(text)
    run.font.name = FONT_BODY
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = C_H2
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    set_line_spacing(p)
    return p

def add_h3(doc, text):
    global _ch
    _ch[2] += 1
    label = "{}.{}.{}  {}".format(_ch[0], _ch[1], _ch[2], text)
    p = doc.add_paragraph()
    p.style = doc.styles['Heading 3']
    run = p.add_run(label)
    run.font.name = FONT_BODY
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = C_H3
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    set_line_spacing(p)
    return p

def add_h3_raw(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles['Heading 3']
    run = p.add_run(text)
    run.font.name = FONT_BODY
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = C_H3
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    set_line_spacing(p)
    return p

def body(doc, text, bold=False, italic=False):
    p = doc.add_paragraph()
    p.style = doc.styles['Normal']
    run = p.add_run(text)
    run.font.name = FONT_BODY
    run.font.size = Pt(11)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = C_BLACK
    set_line_spacing(p, 1.15)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    return p

def bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    run = p.add_run(text)
    run.font.name = FONT_BODY
    run.font.size = Pt(11)
    run.font.color.rgb = C_BLACK
    set_line_spacing(p, 1.15)
    if level > 0:
        p.paragraph_format.left_indent = Inches(0.5 * (level + 1))
    return p

def numbered(doc, text):
    p = doc.add_paragraph(style='List Number')
    run = p.add_run(text)
    run.font.name = FONT_BODY
    run.font.size = Pt(11)
    run.font.color.rgb = C_BLACK
    set_line_spacing(p, 1.15)
    return p

def code_block(doc, text):
    lines = text.split('\n')
    for line in lines:
        p = doc.add_paragraph()
        p.style = doc.styles['Normal']
        run = p.add_run(line if line else " ")
        run.font.name = FONT_CODE
        run.font.size = Pt(10)
        run.font.color.rgb = C_BLACK
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.left_indent = Inches(0.3)
        p.paragraph_format.right_indent = Inches(0.3)
        set_shading(p, SHD_GRAY)

def callout(doc, ctype, title, content):
    map_ = {
        'lab':  ('1F7A1F', SHD_GREEN,  '🖥  LAB'),
        'exam': ('7F6000', SHD_YELLOW, '⚠  EXAM ALERT'),
        'tip':  ('1F4E79', SHD_BLUE,   '💡 REAL-WORLD TIP'),
        'pt':   ('833C00', SHD_ORANGE, '📁 PACKET TRACER FILE'),
        'cmd':  ('44337A', SHD_PURPLE, '📋 COMMAND REFERENCE'),
    }
    hdr_hex, body_hex, default_title = map_.get(ctype, ('333333', SHD_GRAY, title))
    display_title = title if title else default_title
    tbl = doc.add_table(rows=2, cols=1)
    tbl.style = 'Table Grid'
    hdr_cell = tbl.cell(0, 0)
    set_shading(hdr_cell, hdr_hex)
    hp = hdr_cell.paragraphs[0]
    hr = hp.add_run(display_title)
    hr.font.name = FONT_BODY
    hr.font.size = Pt(11)
    hr.font.bold = True
    hr.font.color.rgb = C_WHITE
    body_cell = tbl.cell(1, 0)
    set_shading(body_cell, body_hex)
    bp = body_cell.paragraphs[0]
    if isinstance(content, str):
        content = [content]
    first = True
    for line in content:
        if first:
            p = bp
            first = False
        else:
            p = body_cell.add_paragraph()
        r = p.add_run(line)
        r.font.name = FONT_BODY
        r.font.size = Pt(11)
        r.font.color.rgb = C_BLACK
    doc.add_paragraph()

def make_table(doc, headers, rows):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = 'Table Grid'
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    hrow = tbl.rows[0]
    for i, h in enumerate(headers):
        cell = hrow.cells[i]
        set_shading(cell, "1F4E79")
        p = cell.paragraphs[0]
        r = p.add_run(h)
        r.font.name = FONT_BODY
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
    for ri, row_data in enumerate(rows):
        row = tbl.rows[ri + 1]
        bg = "F2F2F2" if ri % 2 == 0 else "FFFFFF"
        for ci, cell_text in enumerate(row_data):
            cell = row.cells[ci]
            set_shading(cell, bg)
            p = cell.paragraphs[0]
            r = p.add_run(str(cell_text))
            r.font.name = FONT_BODY
            r.font.size = Pt(10)
            r.font.color.rgb = C_BLACK
    doc.add_paragraph()
    return tbl

def pb(doc):
    doc.add_page_break()

# ── Cover Page ───────────────────────────────────────────────

def cover_page(doc):
    for _ in range(5):
        p = doc.add_paragraph()
        set_line_spacing(p)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Complete Hands-On Networking Mastery:")
    r.font.name = FONT_BODY
    r.font.size = Pt(28)
    r.font.bold = True
    r.font.color.rgb = C_H1

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run("CompTIA Network+ & Cisco CCNA Certification Tutorial")
    r2.font.name = FONT_BODY
    r2.font.size = Pt(22)
    r2.font.bold = True
    r2.font.color.rgb = C_H2

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r3 = p3.add_run("From Zero to Expert")
    r3.font.name = FONT_BODY
    r3.font.size = Pt(18)
    r3.font.bold = False
    r3.font.italic = True
    r3.font.color.rgb = C_H3

    for _ in range(3):
        doc.add_paragraph()

    for line in ["Version: v1.0", "Prepared by: AI Networking Curriculum Expert", "Date: April 2026"]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(line)
        r.font.name = FONT_BODY
        r.font.size = Pt(12)
        r.font.color.rgb = C_BLACK

    pb(doc)

# ── TOC Placeholder ──────────────────────────────────────────

def toc_section(doc):
    add_h1_raw(doc, "Table of Contents")
    body(doc, "[ This Table of Contents will be automatically generated by Microsoft Word. "
         "To update it: right-click anywhere in this section → Update Field → Update entire table. ]",
         italic=True)
    body(doc, "Alternatively, navigate to References → Table of Contents → Automatic Table 1 to insert a live TOC.")
    for ch in [
        "Chapter 1: Environment Configuration & Lab Setup",
        "Chapter 2: Networking Fundamentals",
        "Chapter 3: IP Addressing, Subnetting & IPv6",
        "Chapter 4: Network Devices, Protocols & Services",
        "Chapter 5: Switching & VLANs",
        "Chapter 6: Routing Concepts & Static Routing",
        "Chapter 7: Dynamic Routing Protocols",
        "Chapter 8: Wireless Networks & WAN Technologies",
        "Chapter 9: Network Security Fundamentals",
        "Chapter 10: Network Operations, Automation & Programmability",
        "Chapter 11: Comprehensive Practical Labs & Real-Life Scenarios",
        "Chapter 12: Exam Preparation & Practice",
        "Appendix A: Lab .pka File Download Instructions",
        "Appendix B: Glossary of Networking Terms",
        "Appendix C: Recommended Resources",
        "Appendix D: Career Path Guidance",
    ]:
        bullet(doc, ch)
    pb(doc)

# ── How to Use ───────────────────────────────────────────────

def how_to_use(doc):
    add_h1_raw(doc, "How to Use This Tutorial")
    body(doc, "This tutorial is designed for learners who are preparing for the CompTIA Network+ (N10-009) and/or the Cisco CCNA (200-301) certifications. It can be used as a primary study guide, a companion to official courseware, or as a practical lab workbook. The material is structured progressively: each chapter builds on the knowledge of the previous one. Beginners should start at Chapter 1; experienced practitioners can jump to specific chapters using the Table of Contents.")
    body(doc, "Each chapter contains:")
    bullet(doc, "Conceptual explanations with real-world analogies")
    bullet(doc, "Configuration examples using Cisco IOS CLI commands")
    bullet(doc, "Tables comparing protocols, standards, and features")
    bullet(doc, "Callout boxes for special content (see legend below)")
    bullet(doc, "Packet Tracer labs with step-by-step instructions")
    bullet(doc, "Verification and troubleshooting guidance")

    add_h2_raw(doc, "Icons Legend")
    make_table(doc,
        ["Icon", "Type", "Description"],
        [
            ["🖥", "Lab", "Hands-on Packet Tracer or GNS3 lab activity with step-by-step instructions"],
            ["⚠", "Exam Alert", "Critical topic frequently tested on Network+ or CCNA exams"],
            ["💡", "Real-World Tip", "Practical advice from enterprise networking environments"],
            ["📁", "Packet Tracer File", "Reference to a downloadable .pka or .pkt Packet Tracer file"],
            ["📋", "Command Reference", "Quick-reference for related CLI commands"],
        ]
    )

    add_h2_raw(doc, "Recommended Study Path")
    body(doc, "New to networking: Read every chapter sequentially, complete every lab, and review exam alerts before moving on.")
    body(doc, "Network+ only: Focus on Chapters 1-4, 8-9, portions of 5-6, and Chapter 12.")
    body(doc, "CCNA only: All chapters apply. Pay special attention to Chapters 5-7 and 10.")
    body(doc, "Both certifications: Complete the full tutorial. Use Chapter 12 for exam-specific preparation.")

    callout(doc, 'tip', 'Study Tip', "Allocate at least 1–2 hours per chapter for reading plus lab time. Use Packet Tracer (free from Cisco NetAcad) to practice all configurations. Repetition is key — try each lab at least twice before your exam.")
    pb(doc)


# ── Chapter 1: Environment Configuration & Lab Setup ────────

def chapter1(doc):
    add_h1(doc, "Environment Configuration & Lab Setup")
    body(doc, "Before diving into networking theory and configuration, you need a functional lab environment. This chapter walks you through installing the tools you will use throughout this tutorial, configuring your first virtual lab, and mastering essential Cisco IOS CLI navigation skills. A well-configured lab is the single most important factor in developing hands-on networking proficiency.")

    add_h2(doc, "Cisco Packet Tracer Installation")
    body(doc, "Cisco Packet Tracer is a free, feature-rich network simulation tool provided by Cisco through the NetAcad platform. It supports routers, switches, wireless APs, PCs, servers, and IoT devices. All labs in this tutorial are designed for Packet Tracer 8.2 or later.")

    add_h3(doc, "Creating a Free Cisco NetAcad Account")
    numbered(doc, "Open your browser and navigate to https://www.netacad.com")
    numbered(doc, "Click 'Sign Up' in the top-right corner.")
    numbered(doc, "Complete the registration form with your name, email address, and a strong password.")
    numbered(doc, "Verify your email address by clicking the link Cisco sends you.")
    numbered(doc, "Log in to your NetAcad account.")
    numbered(doc, "Navigate to Resources → Packet Tracer, or enroll in the free 'Getting Started with Cisco Packet Tracer' course to unlock the download.")

    add_h3(doc, "Installing Packet Tracer on Windows")
    numbered(doc, "After logging in to NetAcad, go to the Packet Tracer download page.")
    numbered(doc, "Select 'Windows 64-bit' and download the .exe installer (approximately 150–200 MB).")
    numbered(doc, "Run the installer as Administrator: right-click → 'Run as administrator'.")
    numbered(doc, "Accept the license agreement and choose the default installation directory (C:\\Program Files\\Cisco Packet Tracer).")
    numbered(doc, "Complete the installation. Packet Tracer will place a shortcut on your Desktop.")
    numbered(doc, "Launch Packet Tracer. When prompted, log in with your Cisco NetAcad credentials.")
    callout(doc, 'tip', 'Windows Defender Note', "Windows Defender SmartScreen may warn about the installer. Click 'More Info' then 'Run Anyway' — the installer is legitimate. Ensure you downloaded directly from netacad.com.")

    add_h3(doc, "Installing Packet Tracer on macOS")
    numbered(doc, "Download the macOS .dmg installer from the NetAcad Packet Tracer page.")
    numbered(doc, "Double-click the downloaded .dmg to mount the disk image.")
    numbered(doc, "Drag the Cisco Packet Tracer application to your Applications folder.")
    numbered(doc, "Open System Preferences → Security & Privacy → General. Click 'Open Anyway' if macOS blocks the app.")
    numbered(doc, "Launch Packet Tracer from Applications and sign in with your NetAcad credentials.")

    add_h3(doc, "Installing Packet Tracer on Linux (Ubuntu/Debian)")
    numbered(doc, "Download the Linux .deb package from NetAcad.")
    numbered(doc, "Open a terminal and navigate to your Downloads folder: cd ~/Downloads")
    numbered(doc, "Install the package with: sudo dpkg -i CiscoPacketTracer*.deb")
    numbered(doc, "If dependency errors occur, run: sudo apt-get install -f")
    numbered(doc, "Launch Packet Tracer from your application menu or by typing: packettracer")
    code_block(doc, "# Linux install commands\ncd ~/Downloads\nsudo dpkg -i CiscoPacketTracer_821_amd64_signed.deb\nsudo apt-get install -f    # fix any missing dependencies\npackettracer               # launch the application")

    add_h2(doc, "GNS3 Installation Overview")
    body(doc, "GNS3 (Graphical Network Simulator-3) is an open-source network emulator that can run real Cisco IOS images, making it ideal for advanced practice beyond what Packet Tracer supports. While this tutorial primarily uses Packet Tracer, GNS3 is essential for CCNP-level and enterprise-grade simulations.")
    body(doc, "GNS3 Architecture: GNS3 consists of two components: the GNS3 GUI (runs on your local machine) and the GNS3 VM (runs actual router/switch processes). The VM can run on VMware Workstation/Fusion or VirtualBox.")

    bullet(doc, "Download GNS3 from https://www.gns3.com/software/download")
    bullet(doc, "Download the GNS3 VM from the same page (choose the version matching your hypervisor)")
    bullet(doc, "Install the GNS3 application using the wizard; select 'Install GNS3 VM' when prompted")
    bullet(doc, "Import the GNS3 VM (.ova file) into VMware or VirtualBox")
    bullet(doc, "Configure GNS3 to use the VM: Edit → Preferences → GNS3 VM")
    bullet(doc, "Add Cisco IOS images (legally obtained from Cisco): Edit → Preferences → IOS Routers")

    callout(doc, 'tip', 'GNS3 vs Packet Tracer', "Packet Tracer is sufficient for all Network+ and CCNA exam topics. Use GNS3 when you need to practice with real IOS images, test advanced features not modelled in PT, or study for CCNP and above. For this tutorial, Packet Tracer is the primary tool.")

    add_h2(doc, "Setting Up a Lab PC or Virtual Machine")
    body(doc, "You can run Packet Tracer on any modern Windows, macOS, or Linux system with at least 4 GB RAM and 4 GB free disk space. However, building dedicated VMs for networking labs is recommended for isolation and snapshot functionality.")

    add_h3(doc, "Recommended VM Specifications")
    make_table(doc,
        ["Component", "Minimum", "Recommended"],
        [
            ["CPU", "Dual-core 2.0 GHz", "Quad-core 3.0+ GHz"],
            ["RAM", "4 GB", "8 GB"],
            ["Storage", "40 GB HDD", "100 GB SSD"],
            ["OS", "Windows 10 / Ubuntu 20.04", "Windows 11 / Ubuntu 22.04 LTS"],
            ["Hypervisor", "VirtualBox 7.x", "VMware Workstation 17 Pro"],
            ["Network Adapter", "NAT or Bridged", "Bridged for real-world simulation"],
        ]
    )
    callout(doc, 'tip', 'Snapshot Strategy', "Take a VM snapshot after each major lab configuration. This allows you to revert to a known-good state quickly if something goes wrong — an essential skill mirroring enterprise change management practices.")

    add_h2(doc, "Downloading Official .pka Files")
    body(doc, "This tutorial references 15 Packet Tracer Activity (.pka) files. Each .pka file contains a pre-built topology with instructions and scoring. See Appendix A for the complete list of filenames and download instructions.")
    bullet(doc, "Log in to Cisco NetAcad (https://www.netacad.com)")
    bullet(doc, "Enroll in the free 'Introduction to Networks' or 'Switching, Routing, and Wireless Essentials' course")
    bullet(doc, "Labs are available in the course under Activities → Packet Tracer")
    bullet(doc, "Alternatively, search for each lab by filename in the Packet Tracer community at https://www.packettracernetwork.com")

    add_h2(doc, "Basic Cisco IOS CLI Navigation")
    body(doc, "Cisco IOS (Internetwork Operating System) is the software running on Cisco routers and switches. All configuration is done through the Command Line Interface (CLI). Understanding CLI navigation is the foundation of all lab work in this tutorial.")

    add_h3(doc, "IOS Privilege Levels and Modes")
    make_table(doc,
        ["Mode", "Prompt", "Access Command", "Description"],
        [
            ["User EXEC", "Router>", "(default on login)", "Limited view-only access; cannot change configuration"],
            ["Privileged EXEC", "Router#", "enable", "Full access to show commands and device management"],
            ["Global Config", "Router(config)#", "configure terminal (or conf t)", "Top-level configuration mode"],
            ["Interface Config", "Router(config-if)#", "interface [type] [id]", "Configure specific interface"],
            ["Line Config", "Router(config-line)#", "line [console|vty|aux] [id]", "Configure console or VTY lines"],
            ["Router Config", "Router(config-router)#", "router [ospf|eigrp|rip]", "Configure routing protocol"],
        ]
    )

    add_h3(doc, "Essential IOS Commands")
    code_block(doc, "! ── Navigation Commands ──────────────────────────────────\nRouter> enable                        ! Enter privileged EXEC mode\nRouter# configure terminal            ! Enter global configuration mode\nRouter(config)# exit                  ! Return to previous mode\nRouter(config)# end                   ! Return directly to privileged EXEC\nRouter# disable                       ! Return to user EXEC mode\n\n! ── Show Commands (Privileged EXEC) ─────────────────────────\nRouter# show running-config           ! Display current active configuration\nRouter# show startup-config           ! Display saved configuration in NVRAM\nRouter# show version                  ! Display IOS version, uptime, hardware\nRouter# show ip interface brief       ! Summary of all interfaces and IP status\nRouter# show interfaces               ! Detailed interface statistics\nRouter# show ip route                 ! Display routing table\nRouter# show arp                      ! Display ARP table\nRouter# show mac address-table        ! Display MAC address table (switches)\nRouter# show cdp neighbors            ! Display directly connected Cisco neighbors\nRouter# show cdp neighbors detail     ! Show IP address of CDP neighbors\n\n! ── Configuration Management ─────────────────────────────────\nRouter# copy running-config startup-config    ! Save config to NVRAM\nRouter# copy running-config tftp             ! Save config to TFTP server\nRouter# erase startup-config                 ! Erase saved config (factory reset)\nRouter# reload                               ! Reboot the device")

    add_h3(doc, "Keyboard Shortcuts and CLI Features")
    make_table(doc,
        ["Shortcut", "Function"],
        [
            ["Tab", "Auto-complete a partial command"],
            ["?", "Context-sensitive help; show available commands or options"],
            ["Ctrl+C", "Abort current command or exit setup mode"],
            ["Ctrl+Z", "Exit configuration mode and return to privileged EXEC"],
            ["Ctrl+A", "Move cursor to beginning of command line"],
            ["Ctrl+E", "Move cursor to end of command line"],
            ["Up Arrow", "Recall previous command from history buffer"],
            ["Down Arrow", "Move forward through command history"],
            ["show history", "Display last 10 commands entered"],
            ["terminal history size [n]", "Set history buffer size (max 256)"],
            ["no [command]", "Negate or remove a previously entered command"],
        ]
    )

    code_block(doc, "! ── Using Context Help ──────────────────────────────────\nRouter# sh?                           ! Shows all commands beginning with 'sh'\nRouter# show ?                        ! Lists all options for the show command\nRouter# show ip ?                     ! Lists sub-options for 'show ip'\n\n! ── Abbreviation Examples ────────────────────────────────────\nRouter# sh ip int br                  ! Abbreviated: show ip interface brief\nRouter# conf t                        ! Abbreviated: configure terminal\nRouter# int g0/0                      ! Abbreviated: interface GigabitEthernet0/0\nRouter# wr                            ! Write (save) running-config to startup-config\n\n! ── Error Messages ───────────────────────────────────────────\n! ^ symbol indicates where the error occurred\nRouter# shoe ip route\n          ^\n% Invalid input detected at '^' marker.")

    callout(doc, 'exam', 'Exam Alert', "Know the difference between 'copy running-config startup-config' and 'write memory' (wr) — both save the config, but the CCNA exam may reference either. The 'erase startup-config' command only erases NVRAM; the router must be reloaded for it to take effect.")

    add_h2(doc, "Lab 1: First Packet Tracer Session")
    callout(doc, 'lab', '🖥  Lab 1.1 – Connect Two PCs Through a Switch', [
        "Objective: Build a basic network in Packet Tracer, assign IP addresses, and verify connectivity with ping.",
        "",
        "Topology: PC0 (192.168.1.1/24) -- [FastEthernet] -- Switch0 -- [FastEthernet] -- PC1 (192.168.1.2/24)",
        "",
        "Step 1: Open Packet Tracer and create a new blank project (File → New).",
        "Step 2: From the device bar, drag two PCs (End Devices → PC) to the workspace.",
        "Step 3: Drag one 2960 switch (Network Devices → Switches → 2960) to the workspace.",
        "Step 4: Select the Copper Straight-Through cable (lightning bolt icon, then straight-through).",
        "Step 5: Connect PC0 FastEthernet0 to Switch0 FastEthernet0/1.",
        "Step 6: Connect PC1 FastEthernet0 to Switch0 FastEthernet0/2.",
        "Step 7: Click PC0 → Desktop → IP Configuration. Set IP: 192.168.1.1, Subnet: 255.255.255.0.",
        "Step 8: Click PC1 → Desktop → IP Configuration. Set IP: 192.168.1.2, Subnet: 255.255.255.0.",
        "Step 9: Wait for the port LEDs to turn green (STP converging).",
        "Step 10: Click PC0 → Desktop → Command Prompt. Type: ping 192.168.1.2",
        "Expected result: 5 packets sent, 5 received, 0% loss.",
        "",
        "Verification — Check Switch MAC Table:",
        "  Click Switch0 → CLI tab",
        "  Switch> enable",
        "  Switch# show mac address-table",
        "  You will see entries for both PC MAC addresses mapped to Fa0/1 and Fa0/2.",
    ])
    pb(doc)


# ── Chapter 2: Networking Fundamentals ──────────────────────

def chapter2(doc):
    add_h1(doc, "Networking Fundamentals (Network+ 1.0 + CCNA 1.0)")
    body(doc, "This chapter covers the foundational concepts of networking that underpin every topic in the Network+ and CCNA certifications. You will learn how data travels through networks using the OSI and TCP/IP reference models, understand physical and logical network topologies, and master the fundamentals of Ethernet switching. These concepts form the theoretical backbone for every practical skill covered in subsequent chapters.")

    add_h2(doc, "The OSI Reference Model")
    body(doc, "The Open Systems Interconnection (OSI) model, developed by ISO in 1984, is a conceptual framework that divides network communications into seven distinct layers. Each layer has well-defined responsibilities and interacts with the layers directly above and below it. The OSI model is essential for troubleshooting: by identifying which layer a problem resides in, you can narrow down the possible causes rapidly.")
    body(doc, "Memory Aid for OSI Layers (top to bottom): 'All People Seem To Need Data Processing' (Application, Presentation, Session, Transport, Network, Data Link, Physical). Bottom to top: 'Please Do Not Throw Sausage Pizza Away'.")

    make_table(doc,
        ["Layer #", "Layer Name", "PDU", "Key Protocols / Technologies", "Devices"],
        [
            ["7", "Application", "Data", "HTTP, HTTPS, FTP, SMTP, DNS, DHCP, SNMP, Telnet, SSH", "Hosts, Servers"],
            ["6", "Presentation", "Data", "SSL/TLS, JPEG, MPEG, ASCII, EBCDIC, encryption/compression", "Hosts"],
            ["5", "Session", "Data", "NetBIOS, RPC, SQL sessions, NFS, SMB session establishment", "Hosts"],
            ["4", "Transport", "Segment (TCP) / Datagram (UDP)", "TCP (connection-oriented), UDP (connectionless), port numbers", "Hosts, Firewalls"],
            ["3", "Network", "Packet", "IPv4, IPv6, ICMP, ARP (logical), OSPF, EIGRP, RIP", "Routers, L3 Switches"],
            ["2", "Data Link", "Frame", "Ethernet (802.3), Wi-Fi (802.11), PPP, HDLC, VLANs (802.1Q)", "Switches, Bridges, NICs"],
            ["1", "Physical", "Bit", "Electrical signals, light pulses, radio waves, RJ-45, fiber, coax", "Hubs, Repeaters, Cables"],
        ]
    )

    add_h3(doc, "Layer 7 – Application Layer")
    body(doc, "The Application layer provides network services directly to end-user applications. It is not the application itself (like your browser), but the protocols that applications use to communicate over the network. Common protocols include HTTP/HTTPS (web browsing), SMTP/IMAP/POP3 (email), FTP/SFTP (file transfer), DNS (name resolution), DHCP (IP address assignment), and SSH/Telnet (remote management). When troubleshooting, if you can ping a host but cannot browse to it, the issue likely lies at Layer 7 (DNS failure, web server misconfiguration).")

    add_h3(doc, "Layer 6 – Presentation Layer")
    body(doc, "The Presentation layer is responsible for data formatting, translation, compression, and encryption. It ensures that data sent by the Application layer of one system can be read by the Application layer of another, even if they use different internal data formats. Examples include SSL/TLS encryption (which secures HTTPS traffic), JPEG/PNG image formatting, MPEG video encoding, and character encoding translation (ASCII to EBCDIC). In practice, Layers 5, 6, and 7 are often handled together by modern application frameworks.")

    add_h3(doc, "Layer 5 – Session Layer")
    body(doc, "The Session layer establishes, manages, and terminates communication sessions between applications. It provides session checkpointing (allowing a data transfer to resume after a failure) and synchronization. Examples: NetBIOS (used by early Windows networking), Remote Procedure Call (RPC) sessions, NFS (Network File System) connections, and SMB (Windows file sharing). The Session layer distinguishes between multiple simultaneous conversations between the same two hosts.")

    add_h3(doc, "Layer 4 – Transport Layer")
    body(doc, "The Transport layer provides end-to-end communication services for applications and is responsible for segmentation, flow control, error correction, and multiplexing (using port numbers to deliver data to the correct application).")
    make_table(doc,
        ["Feature", "TCP", "UDP"],
        [
            ["Connection type", "Connection-oriented (3-way handshake)", "Connectionless"],
            ["Reliability", "Guaranteed delivery, retransmission", "Best-effort, no retransmission"],
            ["Ordering", "Sequenced delivery", "No sequencing"],
            ["Flow control", "Yes (windowing, sliding window)", "No"],
            ["Header size", "20 bytes minimum", "8 bytes"],
            ["Speed", "Slower (overhead)", "Faster (low overhead)"],
            ["Use cases", "HTTP, FTP, SSH, SMTP, database", "DNS queries, DHCP, VoIP, video streaming, TFTP"],
        ]
    )
    body(doc, "TCP Three-Way Handshake: SYN (client to server) → SYN-ACK (server to client) → ACK (client to server). This process establishes a reliable connection before any data is exchanged. TCP also uses a four-way teardown to gracefully close connections: FIN → ACK → FIN → ACK.")

    add_h3(doc, "Layer 3 – Network Layer")
    body(doc, "The Network layer handles logical addressing (IP addresses) and routing — determining the best path for packets to travel from source to destination across multiple networks. Key responsibilities: logical addressing (IPv4/IPv6), path determination, packet forwarding, and fragmentation/reassembly. Routers operate at Layer 3. The key protocols are IPv4, IPv6, ICMP (used by ping and traceroute), and routing protocols (OSPF, EIGRP, BGP).")

    add_h3(doc, "Layer 2 – Data Link Layer")
    body(doc, "The Data Link layer transfers data between adjacent network nodes (node-to-node delivery) and handles physical addressing using MAC addresses. It also provides error detection (via CRC in the Ethernet frame trailer) and media access control. Switches operate at Layer 2 and use MAC addresses to forward frames. The Data Link layer is divided into two sublayers: Logical Link Control (LLC – 802.2) which interfaces with Layer 3, and Media Access Control (MAC – 802.3) which interfaces with Layer 1.")

    add_h3(doc, "Layer 1 – Physical Layer")
    body(doc, "The Physical layer deals with the transmission and reception of raw bit streams over a physical medium. It defines electrical voltage levels, cable specifications, connector types, data rates, and wireless signal modulation. Examples: RJ-45 connectors, fiber optic cables, 1000BASE-T (Gigabit Ethernet over copper), 802.11ax (Wi-Fi 6), and RS-232 serial.")

    callout(doc, 'exam', 'Exam Alert – OSI Troubleshooting', "Exam questions often describe a network problem and ask which OSI layer is affected. Remember: Layer 1 = physical cable/signal problems; Layer 2 = MAC/switching issues; Layer 3 = IP routing; Layer 4 = TCP/UDP port problems; Layers 5-7 = application issues. Also know that the term 'segment' belongs to Layer 4 (TCP), 'packet' to Layer 3, and 'frame' to Layer 2.")

    add_h2(doc, "The TCP/IP Model")
    body(doc, "The TCP/IP model (also called the Internet model or DoD model) is the practical model used in real-world networking. Unlike the theoretical OSI model, TCP/IP was developed based on the actual protocols used in ARPANET and the modern Internet. It has four layers.")

    make_table(doc,
        ["TCP/IP Layer", "OSI Equivalent", "Protocols"],
        [
            ["Application (Layer 4)", "OSI Layers 5, 6, 7", "HTTP, HTTPS, FTP, SFTP, SSH, Telnet, SMTP, IMAP, POP3, DNS, DHCP, SNMP, NTP"],
            ["Transport (Layer 3)", "OSI Layer 4", "TCP, UDP"],
            ["Internet (Layer 2)", "OSI Layer 3", "IPv4, IPv6, ICMP, ARP, OSPF, EIGRP, BGP"],
            ["Network Access / Link (Layer 1)", "OSI Layers 1 and 2", "Ethernet (802.3), Wi-Fi (802.11), PPP, Frame Relay, ATM"],
        ]
    )
    body(doc, "The TCP/IP model is more practical for engineers because it maps directly to how protocols are actually implemented in network stacks. Operating systems like Linux and Windows implement the TCP/IP stack at the kernel level. When a web browser sends an HTTP request, the application hands data down through the TCP/IP stack: Application → Transport (TCP adds port numbers and sequence numbers) → Internet (IP adds source/destination addresses) → Network Access (Ethernet adds MAC addresses and sends bits on the wire).")

    add_h2(doc, "Network Topologies")
    body(doc, "Network topology describes the arrangement of devices and connections in a network. There are two types of topology: physical (how cables/devices are physically arranged) and logical (how data flows through the network).")

    add_h3(doc, "Bus Topology")
    body(doc, "In a bus topology, all devices share a single communication medium (coaxial cable). Data sent by any device travels along the entire bus and is received by all devices, but only the intended recipient processes it. Terminators at each end of the bus absorb signals and prevent reflection. Advantages: simple, inexpensive. Disadvantages: a single cable break disrupts the entire network; performance degrades as more devices are added; CSMA/CD required. Used in early Ethernet (10BASE5 thicknet, 10BASE2 thinnet). Rarely used today.")

    add_h3(doc, "Star Topology")
    body(doc, "The most common modern topology. All devices connect to a central device (switch or hub). Data passes through the central device to reach its destination. Advantages: easy to troubleshoot (only the cable between a device and the switch affects that device), easy to add/remove devices. Disadvantages: single point of failure at the central switch (mitigated with redundant switches). Modern Ethernet networks use extended star (hierarchical star) topology.")

    add_h3(doc, "Ring Topology")
    body(doc, "Devices are connected in a circular chain. Data travels in one direction (unidirectional ring) or both directions (bidirectional/dual ring). Token Ring (IEEE 802.5) used a token-passing mechanism. FDDI (Fiber Distributed Data Interface) used a dual-ring for fault tolerance. Advantages: predictable performance, no collisions (token passing). Disadvantages: a break in the ring can bring down the network (single ring); adding/removing devices disrupts traffic. Ring topology is rarely used in modern LANs but remains relevant in Metro Ethernet rings (SONET/SDH) and industrial networks.")

    add_h3(doc, "Mesh Topology")
    body(doc, "Every device connects directly to every other device (full mesh) or at least two other devices (partial mesh). Full mesh provides maximum redundancy but is expensive and complex. A full mesh of n nodes requires n(n-1)/2 connections. Partial mesh is a compromise. Used in WAN environments (MPLS networks, Internet backbone), military communications, and IoT mesh networks (Zigbee, Z-Wave). Modern SD-WAN solutions create logical mesh overlays over physical WAN links.")

    add_h3(doc, "Hybrid Topology")
    body(doc, "A hybrid topology combines two or more topology types. Most enterprise networks use a hierarchical three-tier model: Core layer (high-speed ring or partial mesh between core switches) → Distribution layer (star connections from core to distribution) → Access layer (star connections from distribution to access switches). This provides redundancy, scalability, and manageability.")

    add_h2(doc, "Network Types")
    make_table(doc,
        ["Type", "Full Name", "Coverage Area", "Description"],
        [
            ["PAN", "Personal Area Network", "~10 meters", "Connects personal devices: phone, laptop, smartwatch via Bluetooth, USB, NFC"],
            ["LAN", "Local Area Network", "Building/campus", "High-speed network within one location; IEEE 802.3 Ethernet, 802.11 Wi-Fi"],
            ["WLAN", "Wireless LAN", "Building/campus", "LAN using wireless technology (802.11); part of LAN infrastructure"],
            ["MAN", "Metropolitan Area Network", "City/metro area", "Interconnects multiple LANs across a city; Metro Ethernet, fiber rings"],
            ["WAN", "Wide Area Network", "Country/continent", "Connects geographically dispersed sites; MPLS, leased lines, Internet, satellite"],
            ["SAN", "Storage Area Network", "Data center", "High-speed network connecting servers to storage arrays; iSCSI, Fibre Channel"],
            ["CAN", "Campus Area Network", "Multi-building campus", "Multiple buildings within a limited geographic area; university/corporate campus"],
        ]
    )

    add_h2(doc, "Cabling Standards")
    body(doc, "Physical cabling is the foundation of network infrastructure. Selecting the right cable type for a given application requires understanding bandwidth, distance limitations, interference susceptibility, and cost.")

    add_h3(doc, "Twisted Pair Copper Cable")
    make_table(doc,
        ["Standard", "Category", "Max Speed", "Max Distance", "Description"],
        [
            ["Cat5e", "Category 5 Enhanced", "1 Gbps", "100 m", "Supports Gigabit Ethernet; most common in legacy installs; 100 MHz bandwidth"],
            ["Cat6", "Category 6", "1 Gbps (10 Gbps to 55m)", "100 m", "Reduced crosstalk; 250 MHz bandwidth; tighter construction; backward compatible"],
            ["Cat6a", "Category 6 Augmented", "10 Gbps", "100 m", "Full 10 Gbps at 100 m; 500 MHz bandwidth; required for 10GBASE-T"],
            ["Cat7", "Category 7", "10 Gbps", "100 m", "Shielded (S/FTP); 600 MHz; proprietary connector (GG45/TERA); rarely used in enterprise"],
            ["Cat8", "Category 8", "25/40 Gbps", "30 m", "Data center use only; 2000 MHz bandwidth; S/FTP shielding required"],
        ]
    )
    body(doc, "T568A vs T568B Wiring Standards: Both are valid EIA/TIA wiring standards for RJ-45 connectors. T568B is more common in the United States. T568A is required for government installations and is used in some international markets. Straight-through cables use the same standard on both ends (T568B/T568B or T568A/T568A). Crossover cables use T568A on one end and T568B on the other (used to connect like devices, though modern NICs and switches support Auto-MDIX making crossover cables mostly obsolete).")
    make_table(doc,
        ["Pin", "T568A", "T568B"],
        [
            ["1", "White/Green", "White/Orange"],
            ["2", "Green", "Orange"],
            ["3", "White/Orange", "White/Green"],
            ["4", "Blue", "Blue"],
            ["5", "White/Blue", "White/Blue"],
            ["6", "Orange", "Green"],
            ["7", "White/Brown", "White/Brown"],
            ["8", "Brown", "Brown"],
        ]
    )

    add_h3(doc, "Fiber Optic Cable")
    body(doc, "Fiber optic cables transmit data as pulses of light through a glass or plastic core. They are immune to electromagnetic interference (EMI), support much longer distances than copper, and provide higher bandwidth. Two main types:")
    bullet(doc, "Single-Mode Fiber (SMF): Narrow core (~8-10 microns). Uses laser light. Supports distances up to 40 km or more. Used for WAN, MAN, long-distance campus backbones. More expensive transceivers. Yellow jacket (typical).")
    bullet(doc, "Multi-Mode Fiber (MMF): Wider core (50 or 62.5 microns). Uses LED light. Supports shorter distances (up to 550 m for OM3/OM4 at 10 Gbps). Used within data centers and buildings. Less expensive. Orange or aqua jacket (typical).")

    add_h3(doc, "Rollover/Console Cable")
    body(doc, "The Cisco rollover cable (also called a console cable) is used to connect a PC to the console port of a Cisco router or switch for out-of-band management. It has an RJ-45 connector on the router end and a DB-9 serial or USB connector on the PC end. Each pin is reversed: pin 1 connects to pin 8, pin 2 to pin 7, etc. Modern Cisco devices often include a mini-USB or USB-A console port eliminating the need for a physical rollover cable with an adapter.")

    add_h3(doc, "Power over Ethernet (PoE)")
    body(doc, "PoE allows network switches to deliver electrical power along Ethernet cables to powered devices (PDs) such as IP phones, wireless access points, IP cameras, and IoT devices, eliminating the need for separate power supplies.")
    make_table(doc,
        ["Standard", "IEEE", "Max Power", "Notes"],
        [
            ["PoE", "802.3af", "15.4 W", "Supports basic IP phones and older APs; 350 mA at 48V"],
            ["PoE+", "802.3at", "30 W", "For modern APs, PTZ cameras, video phones"],
            ["PoE++", "802.3bt Type 3", "60 W", "High-power devices; LED lighting, advanced APs"],
            ["PoE++", "802.3bt Type 4", "100 W", "Laptops, large displays, high-end APs"],
        ]
    )

    add_h2(doc, "Ethernet Switching Fundamentals")
    body(doc, "Ethernet is defined by IEEE 802.3 and is the dominant LAN technology. Understanding how Ethernet switches work is fundamental to the CCNA exam and real-world network administration.")

    add_h3(doc, "Ethernet Frame Structure")
    body(doc, "An Ethernet frame (IEEE 802.3) consists of the following fields:")
    make_table(doc,
        ["Field", "Size", "Description"],
        [
            ["Preamble", "7 bytes", "Alternating 1010... pattern for clock synchronization"],
            ["Start Frame Delimiter (SFD)", "1 byte", "10101011 – marks start of frame"],
            ["Destination MAC Address", "6 bytes", "48-bit hardware address of destination NIC"],
            ["Source MAC Address", "6 bytes", "48-bit hardware address of sending NIC"],
            ["EtherType / Length", "2 bytes", "Protocol type (e.g., 0x0800=IPv4, 0x86DD=IPv6, 0x8100=VLAN) or length"],
            ["Payload (Data)", "46–1500 bytes", "Encapsulated Layer 3 packet (MTU = 1500 bytes)"],
            ["Frame Check Sequence (FCS)", "4 bytes", "CRC-32 error detection; receiver recalculates and compares"],
        ]
    )

    add_h3(doc, "MAC Address Table and Frame Forwarding")
    body(doc, "A Layer 2 switch maintains a MAC address table (also called CAM table — Content Addressable Memory). The switch learns MAC addresses dynamically by examining the source MAC address of incoming frames and recording which port they arrived on. When forwarding a frame:")
    numbered(doc, "If the destination MAC is known in the MAC table, the switch forwards the frame only to that specific port (unicast forwarding).")
    numbered(doc, "If the destination MAC is unknown (not in the table), the switch floods the frame out all ports except the incoming port (unknown unicast flooding).")
    numbered(doc, "If the destination is a broadcast (FF:FF:FF:FF:FF:FF), the switch floods out all ports except the incoming port.")
    numbered(doc, "If the destination is a multicast, the switch floods to all multicast-subscribed ports (or all ports if no IGMP snooping).")

    add_h3(doc, "CSMA/CD and Full Duplex")
    body(doc, "CSMA/CD (Carrier Sense Multiple Access with Collision Detection) was the media access method for half-duplex Ethernet. Before transmitting, a device listens (carrier sense). If the medium is idle, it transmits. If two devices transmit simultaneously, a collision occurs — both devices detect it, stop transmitting, wait a random back-off time (exponential backoff), then retransmit. With full-duplex Ethernet (the standard since Gigabit Ethernet), each device has dedicated send and receive paths, so collisions are impossible and CSMA/CD is not used. Modern switches always operate in full-duplex mode.")

    callout(doc, 'exam', 'Exam Alert', "The OSI model and its PDU names are tested heavily. Remember: Application=Data, Transport=Segment (TCP) or Datagram (UDP), Network=Packet, Data Link=Frame, Physical=Bit. Also know the difference between a hub (Layer 1, broadcasts all traffic) and a switch (Layer 2, intelligent forwarding).")

    add_h2(doc, "Lab 2: Build Star Topology – Observe MAC Table")
    callout(doc, 'lab', '🖥  Lab 2.1 – Star Topology and MAC Address Table', [
        "Objective: Build a 4-PC star topology, observe dynamic MAC learning on the switch.",
        "",
        "Topology: PC1(192.168.1.1) PC2(192.168.1.2) PC3(192.168.1.3) PC4(192.168.1.4) all connected to Fa0/1-Fa0/4 of Switch1.",
        "",
        "Step 1: Add 4 PCs and 1 Cisco 2960 switch to the workspace.",
        "Step 2: Connect each PC to a different FastEthernet port on the switch (Fa0/1 through Fa0/4).",
        "Step 3: Configure IP addresses on each PC: 192.168.1.1–4 /24.",
        "Step 4: From PC1, ping all other PCs (ping 192.168.1.2, .3, .4).",
        "Step 5: Click Switch1 → CLI → enter privileged EXEC mode.",
        "  Switch> enable",
        "  Switch# show mac address-table",
        "  Expected: Four dynamic entries mapping each PC MAC to Fa0/1–Fa0/4.",
        "",
        "Step 6: Observe that before pinging, the MAC table may be empty.",
        "  After pinging, MAC addresses are learned and appear in the table.",
        "  MAC entries age out after 300 seconds (default) if no traffic is seen.",
        "",
        "Step 7: Check the aging timer:",
        "  Switch# show mac address-table aging-time",
        "  Default: 300 seconds (5 minutes)",
        "",
        "Troubleshooting: If pings fail, verify IPs are in the same subnet.",
        "  All PCs must use 192.168.1.x with mask 255.255.255.0 for direct communication.",
    ])
    pb(doc)


# ── Chapter 3: IP Addressing, Subnetting & IPv6 ─────────────

def chapter3(doc):
    add_h1(doc, "IP Addressing, Subnetting & IPv6 (Network+ 1.0 + CCNA 2.0)")
    body(doc, "IP addressing and subnetting are among the most heavily tested topics on both the Network+ and CCNA exams. Mastering subnetting requires practice rather than memorization. This chapter provides the mathematical foundation, step-by-step methodology, and numerous practice problems to build your subnetting speed and confidence.")

    add_h2(doc, "Binary Mathematics for Networking")
    body(doc, "IPv4 addresses are 32-bit binary numbers, typically displayed in dotted-decimal notation. Converting between binary and decimal is an essential skill for subnetting.")

    add_h3(doc, "Binary to Decimal Conversion")
    body(doc, "Each octet in an IPv4 address is 8 bits. The bit values from left to right are: 128, 64, 32, 16, 8, 4, 2, 1. Sum the values of all bits that are set to 1.")
    make_table(doc,
        ["Bit Position", "7", "6", "5", "4", "3", "2", "1", "0"],
        [
            ["Bit Value", "128", "64", "32", "16", "8", "4", "2", "1"],
            ["Binary Example 1", "1", "1", "0", "0", "0", "0", "0", "0"],
            ["Decimal Value 1", "128+64", "=", "192", "", "", "", "", ""],
            ["Binary Example 2", "1", "0", "1", "0", "1", "0", "0", "0"],
            ["Decimal Value 2", "128+32+8", "=", "168", "", "", "", "", ""],
        ]
    )
    body(doc, "Conversion Examples:")
    bullet(doc, "192.168.1.100 in binary:")
    bullet(doc, "  192 = 11000000  (128+64 = 192)", 1)
    bullet(doc, "  168 = 10101000  (128+32+8 = 168)", 1)
    bullet(doc, "    1 = 00000001  (1 = 1)", 1)
    bullet(doc, "  100 = 01100100  (64+32+4 = 100)", 1)
    bullet(doc, "  Full binary: 11000000.10101000.00000001.01100100", 1)
    bullet(doc, "10.0.0.1 in binary: 00001010.00000000.00000000.00000001")
    bullet(doc, "255.255.255.0 in binary: 11111111.11111111.11111111.00000000")

    add_h3(doc, "Decimal to Binary Conversion")
    body(doc, "Method: Repeatedly divide by 2 and note remainders (read bottom to top). OR: Use the subtraction method — subtract the largest possible bit value from the number, set that bit to 1, and continue with the remainder.")
    body(doc, "Example: Convert 172 to binary.")
    bullet(doc, "172 >= 128? YES → bit 7 = 1; remainder = 172 - 128 = 44")
    bullet(doc, "44 >= 64?  NO  → bit 6 = 0")
    bullet(doc, "44 >= 32?  YES → bit 5 = 1; remainder = 44 - 32 = 12")
    bullet(doc, "12 >= 16?  NO  → bit 4 = 0")
    bullet(doc, "12 >= 8?   YES → bit 3 = 1; remainder = 12 - 8 = 4")
    bullet(doc, "4  >= 4?   YES → bit 2 = 1; remainder = 4 - 4 = 0")
    bullet(doc, "0  >= 2?   NO  → bit 1 = 0")
    bullet(doc, "0  >= 1?   NO  → bit 0 = 0")
    bullet(doc, "Result: 10101100 = 172 ✓")

    add_h2(doc, "IPv4 Addressing")
    body(doc, "An IPv4 address is a 32-bit number uniquely identifying a host on a network. It consists of two parts: the network portion (identifies the network) and the host portion (identifies the specific device on that network). The subnet mask determines where the boundary between network and host bits falls.")

    add_h3(doc, "IPv4 Address Classes")
    make_table(doc,
        ["Class", "First Octet Range", "Default Mask", "Network/Host Bits", "Network Range", "Hosts per Network"],
        [
            ["A", "1 – 126", "255.0.0.0 (/8)", "8/24", "1.0.0.0 – 126.0.0.0", "16,777,214"],
            ["B", "128 – 191", "255.255.0.0 (/16)", "16/16", "128.0.0.0 – 191.255.0.0", "65,534"],
            ["C", "192 – 223", "255.255.255.0 (/24)", "24/8", "192.0.0.0 – 223.255.255.0", "254"],
            ["D", "224 – 239", "N/A", "N/A", "Multicast group addresses", "N/A"],
            ["E", "240 – 255", "N/A", "N/A", "Reserved / experimental", "N/A"],
        ]
    )
    body(doc, "Note: 127.x.x.x is reserved for loopback (localhost). 0.x.x.x is reserved for network identification. Class A, B, and C are unicast (assignable) address classes.")

    add_h3(doc, "Private IPv4 Address Ranges (RFC 1918)")
    make_table(doc,
        ["Class", "Private Range", "CIDR Notation", "Number of Addresses"],
        [
            ["A", "10.0.0.0 – 10.255.255.255", "10.0.0.0/8", "16,777,216"],
            ["B", "172.16.0.0 – 172.31.255.255", "172.16.0.0/12", "1,048,576"],
            ["C", "192.168.0.0 – 192.168.255.255", "192.168.0.0/16", "65,536"],
        ]
    )
    body(doc, "Private addresses are non-routable on the public Internet. They are used within organizations and must be translated to public addresses using NAT before leaving the organization's network. The loopback address 127.0.0.1 (or the full range 127.0.0.0/8) is used for local host testing. The link-local range 169.254.0.0/16 (APIPA) is assigned automatically when DHCP fails.")

    add_h2(doc, "Subnet Masks and CIDR Notation")
    body(doc, "A subnet mask is a 32-bit value with all 1s in the network portion and all 0s in the host portion. CIDR (Classless Inter-Domain Routing) notation expresses the subnet mask as a prefix length — the number of 1 bits in the mask.")
    make_table(doc,
        ["CIDR", "Subnet Mask", "Wildcard Mask", "# Hosts", "# Subnets from Class C"],
        [
            ["/24", "255.255.255.0", "0.0.0.255", "254", "1"],
            ["/25", "255.255.255.128", "0.0.0.127", "126", "2"],
            ["/26", "255.255.255.192", "0.0.0.63", "62", "4"],
            ["/27", "255.255.255.224", "0.0.0.31", "30", "8"],
            ["/28", "255.255.255.240", "0.0.0.15", "14", "16"],
            ["/29", "255.255.255.248", "0.0.0.7", "6", "32"],
            ["/30", "255.255.255.252", "0.0.0.3", "2", "64"],
        ]
    )

    add_h2(doc, "Step-by-Step Subnetting")
    body(doc, "Given an IP address and CIDR prefix, you must be able to calculate: the network address, subnet mask, broadcast address, first usable host, last usable host, and number of hosts.")
    body(doc, "Example: Given 192.168.10.75/27, find all subnet details.")
    numbered(doc, "Subnet mask: /27 = 255.255.255.224 (binary: 11111111.11111111.11111111.11100000)")
    numbered(doc, "Block size: 256 - 224 = 32 (the increment between subnets)")
    numbered(doc, "Identify which subnet block .75 falls in: 0, 32, 64, 96... — 75 is between 64 and 96, so the subnet is 192.168.10.64/27")
    numbered(doc, "Network address: 192.168.10.64 (first address in block)")
    numbered(doc, "Broadcast address: 192.168.10.95 (next block start - 1 = 96 - 1 = 95)")
    numbered(doc, "First usable host: 192.168.10.65 (network + 1)")
    numbered(doc, "Last usable host: 192.168.10.94 (broadcast - 1)")
    numbered(doc, "Number of usable hosts: 2^5 - 2 = 30 (5 host bits in /27)")

    callout(doc, 'exam', 'Exam Alert – Subnetting Formula', "Number of hosts per subnet = 2^h - 2 where h = number of host bits. Number of subnets = 2^s where s = number of borrowed bits. Block size = 256 - last non-zero octet of subnet mask. These formulas are critical for both exams.")

    add_h2(doc, "VLSM – Variable Length Subnet Masking")
    body(doc, "VLSM allows different subnets within the same major network to use different prefix lengths. This conserves IP address space by assigning subnets sized appropriately for the number of hosts in each network segment. VLSM requires classless routing protocols (OSPF, EIGRP, RIPv2) that include the subnet mask in routing updates.")
    body(doc, "VLSM Design Example: You have been allocated 192.168.50.0/24 and need to create 4 subnets:")
    make_table(doc,
        ["Department", "Required Hosts", "Subnet Required", "Network Address", "Usable Range", "Broadcast"],
        [
            ["Engineering", "50 hosts", "/26 (62 hosts)", "192.168.50.0/26", "192.168.50.1 – .62", "192.168.50.63"],
            ["Sales", "25 hosts", "/27 (30 hosts)", "192.168.50.64/27", "192.168.50.65 – .94", "192.168.50.95"],
            ["HR", "12 hosts", "/28 (14 hosts)", "192.168.50.96/28", "192.168.50.97 – .110", "192.168.50.111"],
            ["Management", "5 hosts", "/29 (6 hosts)", "192.168.50.112/29", "192.168.50.113 – .118", "192.168.50.119"],
        ]
    )
    body(doc, "VLSM Methodology: Always start with the largest requirement. Allocate the smallest subnet that satisfies it. Then address the next largest requirement from the remaining address space.")

    add_h2(doc, "Practice Subnetting Problems")
    body(doc, "Work through these 10 problems independently before checking the answers.")
    make_table(doc,
        ["#", "IP Address/CIDR", "Find: Network, Broadcast, First Host, Last Host, # Hosts"],
        [
            ["Q1", "172.16.45.200/20", "Network: 172.16.32.0 | Broadcast: 172.16.47.255 | First: 172.16.32.1 | Last: 172.16.47.254 | Hosts: 4094"],
            ["Q2", "10.5.88.130/18", "Network: 10.5.64.0 | Broadcast: 10.5.127.255 | First: 10.5.64.1 | Last: 10.5.127.254 | Hosts: 16382"],
            ["Q3", "192.168.1.67/26", "Network: 192.168.1.64 | Broadcast: 192.168.1.127 | First: 192.168.1.65 | Last: 192.168.1.126 | Hosts: 62"],
            ["Q4", "203.0.113.200/29", "Network: 203.0.113.200 | Broadcast: 203.0.113.207 | First: 203.0.113.201 | Last: 203.0.113.206 | Hosts: 6"],
            ["Q5", "10.100.200.50/25", "Network: 10.100.200.0 | Broadcast: 10.100.200.127 | First: 10.100.200.1 | Last: 10.100.200.126 | Hosts: 126"],
            ["Q6", "172.31.100.44/22", "Network: 172.31.100.0 | Broadcast: 172.31.103.255 | First: 172.31.100.1 | Last: 172.31.103.254 | Hosts: 1022"],
            ["Q7", "192.168.5.150/28", "Network: 192.168.5.144 | Broadcast: 192.168.5.159 | First: 192.168.5.145 | Last: 192.168.5.158 | Hosts: 14"],
            ["Q8", "10.0.0.200/30", "Network: 10.0.0.200 | Broadcast: 10.0.0.203 | First: 10.0.0.201 | Last: 10.0.0.202 | Hosts: 2"],
            ["Q9", "172.20.10.5/16", "Network: 172.20.0.0 | Broadcast: 172.20.255.255 | First: 172.20.0.1 | Last: 172.20.255.254 | Hosts: 65534"],
            ["Q10", "192.168.100.220/27", "Network: 192.168.100.192 | Broadcast: 192.168.100.223 | First: 192.168.100.193 | Last: 192.168.100.222 | Hosts: 30"],
        ]
    )

    add_h2(doc, "IPv6 Addressing")
    body(doc, "IPv6 was developed by the IETF to address the exhaustion of IPv4 address space. IPv6 uses 128-bit addresses, providing approximately 3.4 x 10^38 unique addresses — enough to assign billions of addresses to every person on Earth. IPv6 also simplifies network configuration through SLAAC, improves routing efficiency, and includes built-in security (IPsec support).")

    add_h3(doc, "IPv6 Address Notation")
    body(doc, "IPv6 addresses are written as eight groups of four hexadecimal digits, separated by colons: 2001:0DB8:AC10:FE01:0000:0000:0000:0001. Two simplification rules reduce notation length:")
    numbered(doc, "Rule 1 – Leading Zero Compression: Remove leading zeros within each 16-bit group. 0DB8 becomes DB8; 0000 becomes 0.")
    numbered(doc, "Rule 2 – Double Colon Compression: Replace one contiguous sequence of all-zero groups with ::. Can only be used once per address. 2001:DB8:AC10:FE01:0:0:0:1 becomes 2001:DB8:AC10:FE01::1.")

    add_h3(doc, "IPv6 Address Types")
    make_table(doc,
        ["Type", "Prefix", "Description"],
        [
            ["Global Unicast", "2000::/3 (2xxx or 3xxx)", "Publicly routable; equivalent to IPv4 public addresses. Assigned by RIRs."],
            ["Link-Local", "FE80::/10", "Valid only on a single link; NOT routable; required on all IPv6 interfaces; auto-configured"],
            ["Loopback", "::1/128", "Equivalent to 127.0.0.1; used for local host testing"],
            ["Unspecified", "::/128", "Equivalent to 0.0.0.0; used as source before address assignment"],
            ["Unique Local", "FC00::/7 (FD00::/8 common)", "Private addresses; routable within organization but not on Internet (similar to RFC 1918)"],
            ["Multicast", "FF00::/8", "One-to-many communication; FF02::1 (all nodes), FF02::2 (all routers), FF02::5 (OSPF)"],
            ["Anycast", "From global unicast range", "Same address assigned to multiple interfaces; packet delivered to nearest one"],
        ]
    )

    add_h3(doc, "SLAAC and EUI-64")
    body(doc, "SLAAC (Stateless Address AutoConfiguration) allows IPv6 hosts to automatically configure their own addresses without a DHCPv6 server. The process:")
    numbered(doc, "Host generates a link-local address (FE80::/10 + EUI-64 interface identifier).")
    numbered(doc, "Host performs Duplicate Address Detection (DAD) using Neighbor Solicitation to ensure the address is unique.")
    numbered(doc, "Host sends a Router Solicitation (RS) message to the all-routers multicast address FF02::2.")
    numbered(doc, "Router responds with a Router Advertisement (RA) containing the network prefix (e.g., 2001:DB8::/64).")
    numbered(doc, "Host combines the 64-bit prefix from the RA with its EUI-64 interface identifier to form its global unicast address.")
    body(doc, "EUI-64 Process: The 48-bit MAC address is converted to a 64-bit interface identifier by: (1) Inserting FFFE in the middle (between the 3rd and 4th bytes of the MAC), and (2) Flipping the 7th bit (universal/local bit) of the first byte.")
    body(doc, "Example: MAC = 00:1A:2B:3C:4D:5E → Insert FFFE → 00:1A:2B:FF:FE:3C:4D:5E → Flip 7th bit of 00 (00000000, bit 6 → 00000010 = 02) → 02:1A:2B:FF:FE:3C:4D:5E → EUI-64 ID: 021A:2BFF:FE3C:4D5E")

    add_h3(doc, "Dual-Stack Configuration")
    body(doc, "Dual-stack means a device runs both IPv4 and IPv6 simultaneously. This is the recommended migration strategy. Cisco IOS routers support dual-stack natively.")
    code_block(doc, "! Configure dual-stack on an interface\nRouter(config)# interface GigabitEthernet0/0\nRouter(config-if)# ip address 192.168.1.1 255.255.255.0\nRouter(config-if)# ipv6 address 2001:DB8:1:1::1/64\nRouter(config-if)# ipv6 enable\nRouter(config-if)# no shutdown\n\n! Enable IPv6 routing (required on routers)\nRouter(config)# ipv6 unicast-routing\n\n! Verification\nRouter# show ip interface brief\nRouter# show ipv6 interface brief\nRouter# show ipv6 interface GigabitEthernet0/0")

    callout(doc, 'lab', '🖥  Lab 3.1 – IPv4 and IPv6 on Packet Tracer Routers', [
        "Objective: Configure IPv4 and IPv6 dual-stack addressing on two routers.",
        "",
        "Topology: PC1 -- R1 (G0/0 and G0/1) -- R2 (G0/0 and G0/1) -- PC2",
        "  R1 G0/0: 192.168.1.1/24 | 2001:DB8:1:1::1/64  (toward PC1)",
        "  R1 G0/1: 10.0.0.1/30    | 2001:DB8:12::1/64  (WAN link)",
        "  R2 G0/0: 10.0.0.2/30    | 2001:DB8:12::2/64  (WAN link)",
        "  R2 G0/1: 192.168.2.1/24 | 2001:DB8:2:1::1/64  (toward PC2)",
        "",
        "R1 Configuration:",
        "  Router(config)# ipv6 unicast-routing",
        "  Router(config)# hostname R1",
        "  R1(config)# interface GigabitEthernet0/0",
        "  R1(config-if)# ip address 192.168.1.1 255.255.255.0",
        "  R1(config-if)# ipv6 address 2001:DB8:1:1::1/64",
        "  R1(config-if)# no shutdown",
        "  R1(config)# interface GigabitEthernet0/1",
        "  R1(config-if)# ip address 10.0.0.1 255.255.255.252",
        "  R1(config-if)# ipv6 address 2001:DB8:12::1/64",
        "  R1(config-if)# no shutdown",
        "",
        "Verification: R1# show ipv6 interface brief",
        "  GigabitEthernet0/0  [up/up]  FE80::..., 2001:DB8:1:1::1",
        "  GigabitEthernet0/1  [up/up]  FE80::..., 2001:DB8:12::1",
        "",
        "Test IPv6 connectivity: R1# ping ipv6 2001:DB8:12::2",
    ])
    pb(doc)


# ── Chapter 4: Network Devices, Protocols & Services ─────────

def chapter4(doc):
    add_h1(doc, "Network Devices, Protocols & Services (Network+ 1.0 + CCNA 1.0/4.0)")
    body(doc, "This chapter covers the devices and services that make modern networks function. From understanding how DHCP automatically assigns IP addresses to configuring NAT to allow private hosts to access the Internet, these topics are essential for both exam preparation and daily network administration tasks.")

    add_h2(doc, "Network Devices Overview")
    make_table(doc,
        ["Device", "OSI Layer", "Function"],
        [
            ["Hub", "Layer 1", "Repeats all incoming signals out all ports (broadcast domain); half-duplex; replaced by switches"],
            ["Switch", "Layer 2", "Forwards frames based on MAC addresses; each port = collision domain; separates broadcast domains with VLANs"],
            ["Router", "Layer 3", "Routes packets between networks based on IP addresses; separates broadcast domains"],
            ["Layer 3 Switch", "Layer 2/3", "Combines switching and routing; routes between VLANs at wire speed"],
            ["Wireless AP", "Layer 2", "Provides wireless 802.11 connectivity; extends wired LAN to wireless clients"],
            ["WLC", "Layer 2/3", "Wireless LAN Controller; centrally manages multiple APs; CAPWAP protocol"],
            ["Firewall", "Layer 3/4/7", "Filters traffic based on rules; stateful inspection; protects network perimeter"],
            ["IDS", "Layer 3-7", "Intrusion Detection System; monitors and alerts on suspicious traffic (promiscuous/passive mode)"],
            ["IPS", "Layer 3-7", "Intrusion Prevention System; monitors and actively blocks threats (inline mode)"],
            ["Load Balancer", "Layer 4/7", "Distributes incoming traffic across multiple servers for high availability and performance"],
            ["Proxy Server", "Layer 7", "Intermediary for client requests; web filtering, caching, anonymization"],
        ]
    )

    add_h2(doc, "DHCP – Dynamic Host Configuration Protocol")
    body(doc, "DHCP (RFC 2131) automatically assigns IP configuration parameters to hosts: IP address, subnet mask, default gateway, DNS server, and lease duration. DHCP uses UDP port 67 (server) and UDP port 68 (client).")

    add_h3(doc, "DORA Process")
    body(doc, "DORA describes the four-message exchange between DHCP client and server:")
    numbered(doc, "Discover: Client broadcasts (0.0.0.0 → 255.255.255.255) a DHCPDISCOVER message to find available DHCP servers.")
    numbered(doc, "Offer: Server responds with a DHCPOFFER containing an available IP address, mask, gateway, DNS, and lease time.")
    numbered(doc, "Request: Client broadcasts a DHCPREQUEST to formally request the offered IP (also notifies other DHCP servers it didn't accept).")
    numbered(doc, "Acknowledge: Server confirms with a DHCPACK completing the process. The client binds the IP address.")

    add_h3(doc, "DHCP Configuration on Cisco IOS")
    code_block(doc, "! ── Configure DHCP Pool ────────────────────────────────────\nRouter(config)# ip dhcp excluded-address 192.168.1.1 192.168.1.10\nRouter(config)# ip dhcp pool LAN_POOL\nRouter(dhcp-config)# network 192.168.1.0 255.255.255.0\nRouter(dhcp-config)# default-router 192.168.1.1\nRouter(dhcp-config)# dns-server 8.8.8.8 8.8.4.4\nRouter(dhcp-config)# lease 7                    ! 7 days lease\nRouter(dhcp-config)# exit\n\n! ── DHCP Reservation (static binding) ──────────────────────\nRouter(config)# ip dhcp pool PRINTER_STATIC\nRouter(dhcp-config)# host 192.168.1.50 255.255.255.0\nRouter(dhcp-config)# client-identifier 01aa.bbcc.ddee.ff\nRouter(dhcp-config)# default-router 192.168.1.1\n\n! ── DHCP Relay Agent (for clients on different subnet) ──────\nRouter(config)# interface GigabitEthernet0/1\nRouter(config-if)# ip helper-address 192.168.100.10  ! DHCP server IP\n\n! ── Verification Commands ────────────────────────────────────\nRouter# show ip dhcp binding           ! Active DHCP leases\nRouter# show ip dhcp pool             ! Pool utilization statistics\nRouter# show ip dhcp conflict         ! Conflicting IP addresses detected\nRouter# clear ip dhcp binding *       ! Clear all DHCP bindings")

    callout(doc, 'exam', 'Exam Alert – DHCP Relay', "When a DHCP client is on a different subnet from the DHCP server, DHCP broadcasts cannot cross the router. The 'ip helper-address' command on the router interface facing the client converts the DHCP broadcast to a unicast packet directed to the DHCP server. This is a critical exam topic.")

    add_h2(doc, "DNS – Domain Name System")
    body(doc, "DNS (RFC 1034/1035) translates human-readable domain names (www.cisco.com) into IP addresses (72.163.4.161) and vice versa. DNS uses UDP port 53 for queries and responses, and TCP port 53 for zone transfers and large responses (>512 bytes). DNS operates in a hierarchical distributed database structure: Root servers → TLD servers → Authoritative servers.")

    add_h3(doc, "DNS Record Types")
    make_table(doc,
        ["Record Type", "Description", "Example"],
        [
            ["A", "Maps hostname to IPv4 address", "www.example.com → 93.184.216.34"],
            ["AAAA", "Maps hostname to IPv6 address", "www.example.com → 2606:2800:220:1:248:1893:25c8:1946"],
            ["CNAME", "Canonical Name; alias pointing to another hostname", "mail.example.com → example-com.mail.protection.outlook.com"],
            ["MX", "Mail Exchange; identifies mail server for a domain", "example.com → mail.example.com (priority 10)"],
            ["PTR", "Pointer record; reverse DNS (IP to hostname)", "34.216.184.93.in-addr.arpa → www.example.com"],
            ["NS", "Name Server; identifies authoritative DNS servers", "example.com → ns1.example.com, ns2.example.com"],
            ["SOA", "Start of Authority; primary DNS server and zone properties", "Serial number, refresh, retry, expire values"],
            ["TXT", "Text record; used for SPF, DKIM, domain verification", "v=spf1 ip4:1.2.3.4 ~all"],
            ["SRV", "Service record; location of specific services", "_sip._tcp.example.com → priority, weight, port, hostname"],
        ]
    )

    add_h3(doc, "DNS Resolution Process")
    body(doc, "Recursive vs. Iterative Queries:")
    bullet(doc, "Recursive Query: The DNS resolver performs all the work and returns the final answer to the client. The client makes a single request to its configured DNS resolver (usually the ISP or internal DNS server), and the resolver queries multiple servers on behalf of the client.")
    bullet(doc, "Iterative Query: The DNS server returns the best answer it has — often a referral to another server. The client (or resolver) must continue querying until it gets the final answer. Root servers respond to iterative queries.")
    body(doc, "Full Resolution Example for www.cisco.com:")
    numbered(doc, "Client queries local resolver (e.g., 8.8.8.8) for www.cisco.com")
    numbered(doc, "Resolver checks cache — cache miss; queries a Root server")
    numbered(doc, "Root server responds: 'I don't know, but .com TLD servers are at 192.5.6.30'")
    numbered(doc, "Resolver queries .com TLD server at 192.5.6.30")
    numbered(doc, "TLD server responds: 'cisco.com's authoritative NS is at ns1.cisco.com (72.163.247.9)'")
    numbered(doc, "Resolver queries ns1.cisco.com for www.cisco.com")
    numbered(doc, "ns1.cisco.com returns A record: www.cisco.com = 72.163.4.161")
    numbered(doc, "Resolver caches result (per TTL) and returns 72.163.4.161 to client")

    add_h2(doc, "NTP – Network Time Protocol")
    body(doc, "NTP (RFC 5905) synchronizes clocks across network devices. Accurate time is critical for log correlation, certificate validity, and Kerberos authentication (which fails if clocks differ by more than 5 minutes). NTP uses UDP port 123. NTP uses a hierarchical system of stratum levels:")
    make_table(doc,
        ["Stratum", "Description"],
        [
            ["0", "Reference clocks (atomic clocks, GPS); not a network device"],
            ["1", "Primary NTP servers; directly synchronized to stratum 0 devices"],
            ["2", "Servers synchronized from stratum 1; typical enterprise NTP servers"],
            ["3-15", "Downstream servers; each level adds one hop from stratum 0"],
            ["16", "Unsynchronized (clock is not reliable)"],
        ]
    )
    code_block(doc, "! ── NTP Client Configuration ─────────────────────────────\nRouter(config)# ntp server 216.239.35.0 prefer  ! Google NTP\nRouter(config)# ntp server 216.239.35.4\nRouter(config)# clock timezone EST -5\nRouter(config)# clock summer-time EDT recurring\n\n! ── Verification ──────────────────────────────────────────────\nRouter# show ntp status\nRouter# show ntp associations\nRouter# show clock detail")

    add_h2(doc, "Common Application Protocols")
    make_table(doc,
        ["Protocol", "Port(s)", "Transport", "Description"],
        [
            ["HTTP", "80", "TCP", "Hypertext Transfer Protocol; unencrypted web traffic"],
            ["HTTPS", "443", "TCP", "HTTP Secure; encrypted with TLS; web traffic"],
            ["FTP", "20 (data), 21 (control)", "TCP", "File Transfer Protocol; unencrypted"],
            ["SFTP", "22", "TCP", "SSH File Transfer Protocol; encrypted file transfer"],
            ["SSH", "22", "TCP", "Secure Shell; encrypted remote management; replaces Telnet"],
            ["Telnet", "23", "TCP", "Remote management; plaintext; NOT recommended"],
            ["SMTP", "25", "TCP", "Simple Mail Transfer Protocol; sends email between servers"],
            ["DNS", "53", "UDP/TCP", "Domain Name System; name resolution"],
            ["DHCP", "67 (server), 68 (client)", "UDP", "Dynamic Host Configuration Protocol"],
            ["TFTP", "69", "UDP", "Trivial FTP; simple file transfer; used for IOS upgrades"],
            ["HTTP", "80", "TCP", "Unencrypted web"],
            ["POP3", "110", "TCP", "Post Office Protocol v3; downloads email from server (deletes from server)"],
            ["IMAP", "143", "TCP", "Internet Message Access Protocol; reads email on server (leaves on server)"],
            ["HTTPS", "443", "TCP", "Encrypted web"],
            ["SMTPS", "465/587", "TCP", "Encrypted SMTP"],
            ["SNMP", "161 (queries), 162 (traps)", "UDP", "Simple Network Management Protocol"],
            ["Syslog", "514", "UDP", "System logging"],
            ["RDP", "3389", "TCP", "Remote Desktop Protocol"],
        ]
    )

    add_h2(doc, "SNMP – Simple Network Management Protocol")
    body(doc, "SNMP is used for monitoring and managing network devices. An SNMP Manager (NMS – Network Management System) queries SNMP Agents running on network devices. Devices store management data in a MIB (Management Information Base), organized in a tree hierarchy with OIDs (Object Identifiers).")
    make_table(doc,
        ["Version", "Security", "Authentication", "Encryption", "Notes"],
        [
            ["SNMPv1", "Community strings only", "None (plaintext)", "None", "Legacy; not recommended"],
            ["SNMPv2c", "Community strings", "None (plaintext)", "None", "Improved PDU types; still uses cleartext community strings"],
            ["SNMPv3", "Users/groups", "MD5 or SHA", "DES, 3DES, AES", "Enterprise-grade security; required for sensitive environments"],
        ]
    )

    add_h2(doc, "Syslog")
    body(doc, "Syslog is a standard protocol for logging events generated by network devices. Messages are categorized by severity level.")
    make_table(doc,
        ["Level", "Severity", "Keyword", "Description"],
        [
            ["0", "Emergency", "emergencies", "System is unusable"],
            ["1", "Alert", "alerts", "Immediate action required"],
            ["2", "Critical", "critical", "Critical conditions"],
            ["3", "Error", "errors", "Error conditions"],
            ["4", "Warning", "warnings", "Warning conditions"],
            ["5", "Notice", "notifications", "Normal but significant events"],
            ["6", "Informational", "informational", "Informational messages"],
            ["7", "Debug", "debugging", "Detailed debugging information"],
        ]
    )
    code_block(doc, "! ── Syslog Configuration ─────────────────────────────────\nRouter(config)# logging 192.168.1.200          ! Syslog server IP\nRouter(config)# logging trap informational     ! Send level 6 and below\nRouter(config)# logging source-interface Loopback0\nRouter(config)# service timestamps log datetime msec show-timezone\n\n! ── Verify ───────────────────────────────────────────────────\nRouter# show logging")

    add_h2(doc, "NAT and PAT Configuration")
    body(doc, "NAT (Network Address Translation) allows devices with private RFC 1918 addresses to communicate with the public Internet by translating their addresses to public addresses. NAT is configured on the border router and requires designating interfaces as 'inside' (private) or 'outside' (public).")

    add_h3(doc, "NAT Types")
    bullet(doc, "Static NAT: One-to-one mapping between a private IP and a public IP. Used for servers that must be reachable from the Internet (web servers, mail servers).")
    bullet(doc, "Dynamic NAT: Maps private IPs to a pool of public IPs. The mapping changes with each new connection.")
    bullet(doc, "NAT Overload (PAT): Many private IPs share a single public IP, distinguished by unique TCP/UDP port numbers. This is the most common form of NAT in home and small business routers.")

    code_block(doc, "! ── NAT Overload (PAT) Configuration ────────────────────\nRouter(config)# interface GigabitEthernet0/0\nRouter(config-if)# ip nat inside\nRouter(config-if)# exit\nRouter(config)# interface GigabitEthernet0/1\nRouter(config-if)# ip nat outside\nRouter(config-if)# exit\n\n! Create ACL identifying inside hosts\nRouter(config)# access-list 1 permit 192.168.1.0 0.0.0.255\n\n! Configure PAT using outside interface IP\nRouter(config)# ip nat inside source list 1 interface GigabitEthernet0/1 overload\n\n! ── Static NAT Example ────────────────────────────────────────\nRouter(config)# ip nat inside source static 192.168.1.100 203.0.113.10\n\n! ── Verification ──────────────────────────────────────────────\nRouter# show ip nat translations\nRouter# show ip nat statistics\nRouter# debug ip nat              ! Real-time NAT translation events")

    callout(doc, 'lab', '🖥  Lab 4.1 – DHCP Server and NAT/PAT', [
        "Objective: Configure a Cisco router as DHCP server and implement NAT overload.",
        "",
        "Topology: ISP Router (public IP 203.0.113.1) -- R1 G0/1 (203.0.113.2) -- R1 G0/0 (192.168.1.1) -- Switch -- PC1, PC2",
        "",
        "Step 1 – Configure DHCP on R1:",
        "  R1(config)# ip dhcp excluded-address 192.168.1.1 192.168.1.10",
        "  R1(config)# ip dhcp pool LAN",
        "  R1(dhcp-config)# network 192.168.1.0 255.255.255.0",
        "  R1(dhcp-config)# default-router 192.168.1.1",
        "  R1(dhcp-config)# dns-server 8.8.8.8",
        "",
        "Step 2 – Configure NAT Overload:",
        "  R1(config)# interface g0/0",
        "  R1(config-if)# ip nat inside",
        "  R1(config)# interface g0/1",
        "  R1(config-if)# ip nat outside",
        "  R1(config)# access-list 1 permit 192.168.1.0 0.0.0.255",
        "  R1(config)# ip nat inside source list 1 interface g0/1 overload",
        "",
        "Step 3 – Verify on PCs: Desktop → IP Config → DHCP",
        "  Expected: PC receives 192.168.1.11 or higher",
        "  R1# show ip dhcp binding",
        "  Ping ISP router from PC1, then: R1# show ip nat translations",
        "  You will see entries like: tcp 192.168.1.11:1025 → 203.0.113.2:1025",
    ])
    pb(doc)


# ── Chapter 5: Switching & VLANs ────────────────────────────

def chapter5(doc):
    add_h1(doc, "Switching & VLANs (CCNA 2.0 + Network+ 2.0)")
    body(doc, "Switching is at the heart of modern LAN design. VLANs allow network administrators to logically segment a physical network, improving security, performance, and manageability. This chapter covers the complete switching feature set tested on the CCNA 200-301 exam: VLANs, trunking, inter-VLAN routing, Spanning Tree Protocol, EtherChannel, and port security.")

    add_h2(doc, "Switch Initial Configuration")
    body(doc, "Before configuring VLANs and trunks, a switch should be secured with basic configuration including hostname, passwords, and SSH access. All credentials shown below are examples for lab use only — always use strong, unique passwords in production environments.")
    code_block(doc, "! ── Basic Switch Hardening ───────────────────────────────\n! NOTE: Use strong, unique passwords in production. Lab examples only.\nSwitch> enable\nSwitch# configure terminal\nSwitch(config)# hostname SW1\nSW1(config)# no ip domain-lookup\n\n! Secure console line\nSW1(config)# line console 0\nSW1(config-line)# password Cisco123!\nSW1(config-line)# login\nSW1(config-line)# exec-timeout 10 0\nSW1(config-line)# logging synchronous\nSW1(config-line)# exit\n\n! Enable secret (privileged EXEC password – MD5 hashed)\nSW1(config)# enable secret Cisco@Enable1!\n\n! Configure SSH\nSW1(config)# ip domain-name lab.local\nSW1(config)# crypto key generate rsa modulus 2048\nSW1(config)# ip ssh version 2\nSW1(config)# username admin privilege 15 secret Admin@Pass1!\nSW1(config)# line vty 0 15\nSW1(config-line)# transport input ssh\nSW1(config-line)# login local\nSW1(config-line)# exec-timeout 15 0\nSW1(config-line)# exit\n\n! Management SVI\nSW1(config)# interface Vlan1\nSW1(config-if)# ip address 192.168.1.10 255.255.255.0\nSW1(config-if)# no shutdown\nSW1(config)# ip default-gateway 192.168.1.1\n\n! NOTE: 'service password-encryption' uses weak Type 7 (reversible) encryption.\n! It obfuscates passwords in the config but is NOT secure on its own.\n! Always use 'enable secret' (MD5/Type 5) or 'username ... secret' (SHA/Type 9)\n! for privileged access passwords in production deployments.\nSW1(config)# service password-encryption\nSW1(config)# banner motd # Authorized access only! #\nSW1(config)# end\nSW1# copy running-config startup-config")

    add_h2(doc, "VLANs – Virtual Local Area Networks")
    body(doc, "A VLAN is a logical broadcast domain created within a switch (or across multiple switches). Devices in the same VLAN can communicate directly at Layer 2 regardless of which physical switch port they are connected to. Devices in different VLANs cannot communicate without a Layer 3 device (router or Layer 3 switch).")

    add_h3(doc, "Benefits of VLANs")
    bullet(doc, "Security: Isolates sensitive departments (e.g., Finance) from general users")
    bullet(doc, "Performance: Reduces broadcast domain size; less broadcast traffic per VLAN")
    bullet(doc, "Flexibility: Users can move between physical locations without reconfiguration")
    bullet(doc, "Simplified management: Logical grouping by function, not physical location")
    bullet(doc, "Cost reduction: No need for separate physical infrastructure per department")

    add_h3(doc, "VLAN Configuration")
    code_block(doc, "! ── Create VLANs ─────────────────────────────────────────\nSW1(config)# vlan 10\nSW1(config-vlan)# name HR\nSW1(config)# vlan 20\nSW1(config-vlan)# name Engineering\nSW1(config)# vlan 30\nSW1(config-vlan)# name Sales\nSW1(config)# vlan 40\nSW1(config-vlan)# name Management\nSW1(config)# vlan 99\nSW1(config-vlan)# name Native\nSW1(config-vlan)# exit\n\n! ── Assign Access Ports ──────────────────────────────────────\nSW1(config)# interface FastEthernet0/1\nSW1(config-if)# switchport mode access\nSW1(config-if)# switchport access vlan 10\n\nSW1(config)# interface range FastEthernet0/2 - 5\nSW1(config-if-range)# switchport mode access\nSW1(config-if-range)# switchport access vlan 20\n\n! ── Voice VLAN (for IP phones) ──────────────────────────────\nSW1(config)# interface FastEthernet0/10\nSW1(config-if)# switchport mode access\nSW1(config-if)# switchport access vlan 30\nSW1(config-if)# switchport voice vlan 100\n\n! ── Verification ──────────────────────────────────────────────\nSW1# show vlan brief\nSW1# show vlan id 20\nSW1# show interfaces FastEthernet0/1 switchport")

    add_h2(doc, "Trunking – 802.1Q")
    body(doc, "A trunk port carries traffic for multiple VLANs between switches, or between a switch and a router/Layer 3 switch. IEEE 802.1Q is the standard trunking protocol. 802.1Q adds a 4-byte VLAN tag to the Ethernet frame header containing the VLAN ID (12-bit field supporting VLANs 1-4094). The native VLAN is NOT tagged on a trunk (by default VLAN 1, but should be changed for security).")

    code_block(doc, "! ── Configure Trunk Port ─────────────────────────────────\nSW1(config)# interface GigabitEthernet0/1\nSW1(config-if)# switchport trunk encapsulation dot1q   ! (needed on some models)\nSW1(config-if)# switchport mode trunk\nSW1(config-if)# switchport trunk native vlan 99\nSW1(config-if)# switchport trunk allowed vlan 10,20,30,40,99\nSW1(config-if)# no shutdown\n\n! ── DTP (Dynamic Trunking Protocol) – disable for security ──\nSW1(config-if)# switchport nonegotiate\n\n! ── Verification ──────────────────────────────────────────────\nSW1# show interfaces trunk\nSW1# show interfaces GigabitEthernet0/1 switchport")

    callout(doc, 'exam', 'Exam Alert – Native VLAN', "The native VLAN is the one VLAN on a trunk that is sent untagged (without an 802.1Q header). The native VLAN must match on both ends of the trunk, or traffic will be placed into the wrong VLAN (VLAN mismatch error). Best practice: use an unused VLAN as the native VLAN and never assign user devices to it. CDP will warn about native VLAN mismatches.")

    add_h2(doc, "Inter-VLAN Routing")
    body(doc, "Devices in different VLANs cannot communicate without Layer 3 routing. Two common methods are used:")

    add_h3(doc, "Router-on-a-Stick")
    body(doc, "A single physical link between the router and switch is configured as a trunk. The router uses subinterfaces — virtual interfaces for each VLAN — to route between VLANs. Each subinterface has an IP address that serves as the default gateway for its VLAN.")
    code_block(doc, "! ── Router-on-a-Stick (on Router R1) ───────────────────\nR1(config)# interface GigabitEthernet0/0\nR1(config-if)# no ip address\nR1(config-if)# no shutdown\n\nR1(config)# interface GigabitEthernet0/0.10\nR1(config-subif)# encapsulation dot1Q 10\nR1(config-subif)# ip address 192.168.10.1 255.255.255.0\n\nR1(config)# interface GigabitEthernet0/0.20\nR1(config-subif)# encapsulation dot1Q 20\nR1(config-subif)# ip address 192.168.20.1 255.255.255.0\n\nR1(config)# interface GigabitEthernet0/0.30\nR1(config-subif)# encapsulation dot1Q 30\nR1(config-subif)# ip address 192.168.30.1 255.255.255.0\n\nR1(config)# interface GigabitEthernet0/0.99\nR1(config-subif)# encapsulation dot1Q 99 native\nR1(config-subif)# ip address 192.168.99.1 255.255.255.0")

    add_h3(doc, "Layer 3 Switch with SVIs")
    body(doc, "A Layer 3 switch routes between VLANs internally at hardware speed using Switch Virtual Interfaces (SVIs). This is preferred in enterprise environments for its performance advantage over router-on-a-stick.")
    code_block(doc, "! ── Layer 3 Switch Inter-VLAN Routing ──────────────────\nL3SW(config)# ip routing                        ! Enable Layer 3 routing\n\nL3SW(config)# interface Vlan10\nL3SW(config-if)# ip address 192.168.10.1 255.255.255.0\nL3SW(config-if)# no shutdown\n\nL3SW(config)# interface Vlan20\nL3SW(config-if)# ip address 192.168.20.1 255.255.255.0\nL3SW(config-if)# no shutdown\n\nL3SW(config)# interface Vlan30\nL3SW(config-if)# ip address 192.168.30.1 255.255.255.0\nL3SW(config-if)# no shutdown\n\n! ── Routed Port (uplink to router) ──────────────────────────\nL3SW(config)# interface GigabitEthernet1/1\nL3SW(config-if)# no switchport\nL3SW(config-if)# ip address 10.0.0.2 255.255.255.252\nL3SW(config-if)# no shutdown\n\n! ── Default Route ────────────────────────────────────────────\nL3SW(config)# ip route 0.0.0.0 0.0.0.0 10.0.0.1")

    add_h2(doc, "Spanning Tree Protocol (STP)")
    body(doc, "STP (IEEE 802.1D) prevents Layer 2 loops in networks with redundant switch paths. Loops at Layer 2 cause broadcast storms (exponential broadcast flooding), MAC table instability, and frame duplication that can crash a network within seconds.")

    add_h3(doc, "STP Operation")
    body(doc, "STP selects a Root Bridge — the switch with the lowest Bridge ID (BID). The BID = Priority (2 bytes, default 32768) + VLAN ID extension + MAC address (6 bytes). All other switches calculate the cost to reach the Root Bridge on each port. Each non-root bridge selects a Root Port (lowest cost to root). Each network segment selects a Designated Port (the port on the segment with the lowest cost to root). All other ports are placed in Blocking state.")
    make_table(doc,
        ["Port Role", "Description"],
        [
            ["Root Port (RP)", "Port with lowest cost to the Root Bridge; one per non-root switch"],
            ["Designated Port (DP)", "Port on each segment with lowest cost to root; forwards traffic"],
            ["Alternate Port", "Backup path to root; in Blocking state (802.1D terminology: Non-Designated)"],
            ["Backup Port", "Backup to a designated port on the same segment; in Blocking state"],
        ]
    )
    make_table(doc,
        ["STP Port State", "Description", "Duration"],
        [
            ["Blocking", "Receives BPDUs but does not forward frames", "20 seconds (Max Age)"],
            ["Listening", "Participates in STP; sends/receives BPDUs; no frame forwarding", "15 seconds (Forward Delay)"],
            ["Learning", "Learns MAC addresses; no user frame forwarding", "15 seconds (Forward Delay)"],
            ["Forwarding", "Fully operational; forwards frames and learns MACs", "Stable state"],
            ["Disabled", "Port is administratively disabled", "N/A"],
        ]
    )
    body(doc, "Total convergence time for classic 802.1D STP: up to 50 seconds (20 + 15 + 15). RSTP reduces this to 1-2 seconds.")

    add_h3(doc, "RSTP and PVST+")
    body(doc, "RSTP (Rapid Spanning Tree Protocol – IEEE 802.1w) provides much faster convergence than 802.1D by using an active proposal/agreement mechanism instead of passive timers. Key improvements: ports that are point-to-point links can transition directly from Discarding to Forwarding in ~1 second. PVST+ (Per-VLAN Spanning Tree Plus) is Cisco's enhancement running a separate STP instance per VLAN, allowing load balancing across redundant links by making different VLANs use different root bridges.")
    code_block(doc, "! ── Configure RSTP (Rapid PVST+) ───────────────────────\nSW1(config)# spanning-tree mode rapid-pvst\n\n! ── Configure Root Bridge ─────────────────────────────────\nSW1(config)# spanning-tree vlan 10 priority 4096    ! Lowest priority = root\nSW1(config)# spanning-tree vlan 20 priority 8192\n\n! ── Shortcut macros ──────────────────────────────────────────\nSW1(config)# spanning-tree vlan 10 root primary     ! Sets to 24576 or 4096\nSW2(config)# spanning-tree vlan 10 root secondary   ! Sets to 28672\n\n! ── PortFast (skip listening/learning on access ports) ──────\nSW1(config)# interface FastEthernet0/1\nSW1(config-if)# spanning-tree portfast\nSW1(config-if)# spanning-tree bpduguard enable\n\n! ── Verification ──────────────────────────────────────────────\nSW1# show spanning-tree\nSW1# show spanning-tree vlan 10\nSW1# show spanning-tree summary")

    add_h2(doc, "EtherChannel")
    body(doc, "EtherChannel bundles multiple physical links into a single logical link, providing increased bandwidth and redundancy. If one physical link fails, traffic continues on the remaining links without STP reconvergence. EtherChannel appears to STP as a single port.")
    make_table(doc,
        ["Protocol", "Type", "Modes", "Description"],
        [
            ["LACP", "IEEE 802.3ad", "active / passive", "Open standard; active initiates negotiation; passive responds"],
            ["PAgP", "Cisco proprietary", "desirable / auto", "Cisco only; desirable initiates; auto responds"],
            ["Static", "N/A", "on", "No negotiation protocol; both sides must be 'on'; no detection of misconfiguration"],
        ]
    )
    code_block(doc, "! ── Configure EtherChannel (LACP) ─────────────────────\nSW1(config)# interface range GigabitEthernet0/1 - 2\nSW1(config-if-range)# channel-group 1 mode active  ! LACP active\nSW1(config-if-range)# exit\nSW1(config)# interface Port-channel1\nSW1(config-if)# switchport trunk encapsulation dot1q\nSW1(config-if)# switchport mode trunk\nSW1(config-if)# switchport trunk native vlan 99\nSW1(config-if)# switchport trunk allowed vlan 10,20,30,40\n\n! ── Verification ──────────────────────────────────────────────\nSW1# show etherchannel summary\nSW1# show etherchannel port-channel\nSW1# show interfaces Port-channel1")

    add_h2(doc, "Port Security")
    body(doc, "Port security restricts access to switch ports based on MAC addresses. It prevents unauthorized devices from connecting and helps mitigate MAC flooding attacks.")
    code_block(doc, "! ── Port Security Configuration ─────────────────────────\nSW1(config)# interface FastEthernet0/5\nSW1(config-if)# switchport mode access\nSW1(config-if)# switchport port-security                        ! Enable\nSW1(config-if)# switchport port-security maximum 2             ! Max 2 MACs\nSW1(config-if)# switchport port-security mac-address sticky    ! Learn and save MACs\nSW1(config-if)# switchport port-security violation shutdown    ! Action on violation\n\n! Violation Modes:\n!   shutdown  – Port is err-disabled immediately (default)\n!   protect   – Drops violating frames silently; no log\n!   restrict  – Drops violating frames + increments violation counter + log\n\n! ── Manual MAC Binding ───────────────────────────────────────\nSW1(config-if)# switchport port-security mac-address 00AA.BBCC.DDEE\n\n! ── Recover from err-disabled ───────────────────────────────\nSW1(config)# errdisable recovery cause psecure-violation\nSW1(config)# errdisable recovery interval 300\n\n! ── Verification ──────────────────────────────────────────────\nSW1# show port-security interface FastEthernet0/5\nSW1# show port-security address\nSW1# show port-security")

    callout(doc, 'lab', '🖥  Lab 5 Summary – VLANs, Trunking, ROAS, EtherChannel', [
        "Lab 5.1 – Create VLANs and assign ports:",
        "  Create VLANs 10,20,30 on SW1 and SW2. Assign PCs to correct VLANs.",
        "  Configure trunk between SW1 and SW2 on Gi0/1.",
        "  Verify: SW1# show vlan brief   |   SW1# show interfaces trunk",
        "",
        "Lab 5.2 – Router-on-a-Stick:",
        "  Connect R1 Gi0/0 to SW1 Gi0/2 (trunk).",
        "  Configure subinterfaces .10, .20, .30 with IPs matching VLAN subnets.",
        "  Test ping from VLAN 10 PC to VLAN 20 PC — should succeed via R1.",
        "",
        "Lab 5.3 – EtherChannel with LACP:",
        "  Connect SW1 Gi0/3 and Gi0/4 to SW2 Gi0/3 and Gi0/4.",
        "  Configure channel-group 1 mode active on all 4 ports.",
        "  SW1# show etherchannel summary → should show 'SU' (layer2, in use) flags.",
        "  SW1# show spanning-tree → Port-channel1 should appear as single STP port.",
    ])
    pb(doc)


# ── Chapter 6: Routing Concepts & Static Routing ────────────

def chapter6(doc):
    add_h1(doc, "Routing Concepts & Static Routing (CCNA 3.0)")
    body(doc, "Routing is the process of forwarding packets between different networks. Routers examine the destination IP address of each packet and consult their routing table to determine the best path to the destination. This chapter covers how routing tables are built, how static routes work, and how to troubleshoot routing issues — essential knowledge for the CCNA exam and enterprise network administration.")

    add_h2(doc, "Routing Table Structure")
    body(doc, "The routing table (also called the RIB — Routing Information Base) is a database maintained by each router listing known networks and how to reach them. Each entry contains:")
    bullet(doc, "Destination network (network address and prefix length)")
    bullet(doc, "Administrative Distance (AD) — trustworthiness of the route source")
    bullet(doc, "Metric — cost to reach the network (lower is better)")
    bullet(doc, "Next-hop IP address or exit interface")
    bullet(doc, "Route source code (C=connected, S=static, O=OSPF, D=EIGRP, R=RIP, etc.)")
    bullet(doc, "Time since last update")

    add_h3(doc, "Administrative Distance")
    make_table(doc,
        ["Route Source", "Administrative Distance"],
        [
            ["Directly Connected", "0"],
            ["Static Route", "1"],
            ["eBGP (External BGP)", "20"],
            ["EIGRP (Internal)", "90"],
            ["IGRP", "100"],
            ["OSPF", "110"],
            ["IS-IS", "115"],
            ["RIPv1/v2", "120"],
            ["EIGRP (External)", "170"],
            ["iBGP (Internal BGP)", "200"],
            ["Unreachable / Unknown", "255"],
        ]
    )
    body(doc, "When multiple routing protocols know a route to the same destination, the router installs the route with the lowest AD into the routing table. If two routes have the same AD, the metric determines the winner. If both AD and metric are equal, both routes are installed (ECMP — Equal Cost Multi-Path load balancing).")

    add_h3(doc, "Longest Prefix Match")
    body(doc, "When a packet arrives, the router selects the routing table entry with the longest (most specific) matching prefix. Example: If the routing table contains 10.0.0.0/8, 10.1.0.0/16, and 10.1.1.0/24, a packet destined for 10.1.1.5 matches all three. The router forwards using 10.1.1.0/24 because it is the most specific match (longest prefix). A default route 0.0.0.0/0 always has the shortest prefix and is the last resort.")

    add_h2(doc, "Route Types")
    body(doc, "Three types of routes appear in a Cisco routing table:")
    bullet(doc, "Connected routes (C): Automatically added when an interface with an IP address is in 'up/up' state. Represent directly attached networks. AD = 0.")
    bullet(doc, "Local routes (L): Added in IOS 15+; represent the specific host IP address of the router interface itself. Uses /32 mask. AD = 0.")
    bullet(doc, "Static routes (S): Manually configured by the administrator. AD = 1 by default.")
    bullet(doc, "Dynamic routes: Learned from routing protocols (OSPF, EIGRP, RIP, BGP). AD varies by protocol.")

    add_h2(doc, "Static Route Configuration")
    body(doc, "Static routes are used in small networks, stub networks (those with only one path to the rest of the network), and for specific traffic engineering requirements. The command syntax is:")
    code_block(doc, "! Syntax: ip route [destination-network] [mask] [next-hop-IP | exit-interface] [AD]\n\n! ── Example Topology: R1 -- R2 -- R3 ───────────────────────\n!    R1 LAN: 192.168.1.0/24    R1-R2 WAN: 10.0.0.0/30\n!    R2 LAN: 192.168.2.0/24    R2-R3 WAN: 10.0.1.0/30\n!    R3 LAN: 192.168.3.0/24\n\n! ── Static routes on R1 ──────────────────────────────────────\nR1(config)# ip route 192.168.2.0 255.255.255.0 10.0.0.2\nR1(config)# ip route 192.168.3.0 255.255.255.0 10.0.0.2\nR1(config)# ip route 10.0.1.0 255.255.255.252 10.0.0.2\n\n! ── Using exit interface instead of next-hop ──────────────\nR1(config)# ip route 192.168.2.0 255.255.255.0 GigabitEthernet0/1\n! Note: For point-to-point links (serial), exit interface is fine.\n! For Ethernet, always use next-hop IP (or both) to avoid proxy ARP issues.\n\n! ── Both next-hop and exit interface ─────────────────────\nR1(config)# ip route 192.168.2.0 255.255.255.0 GigabitEthernet0/1 10.0.0.2")

    add_h2(doc, "Default Route")
    body(doc, "A default route (gateway of last resort) matches any destination not explicitly in the routing table. It is used by stub routers and edge routers to forward unknown traffic toward the Internet or upstream router.")
    code_block(doc, "! ── Default Route Configuration ────────────────────────\nRouter(config)# ip route 0.0.0.0 0.0.0.0 203.0.113.1   ! Next-hop IP\nRouter(config)# ip route 0.0.0.0 0.0.0.0 GigabitEthernet0/1  ! Exit interface\n\n! ── Verify default route in routing table ─────────────────\nRouter# show ip route\n!  S*    0.0.0.0/0 [1/0] via 203.0.113.1  ← asterisk = candidate default route\n\n! ── Propagate default route in OSPF ──────────────────────\nRouter(config-router)# default-information originate")

    add_h2(doc, "Floating Static Routes")
    body(doc, "A floating static route has a higher AD than the primary dynamic route. It stays hidden in the routing table when the primary route is present, and automatically becomes active if the primary route fails — providing a backup path.")
    code_block(doc, "! Primary route via OSPF (AD 110) – learned automatically\n! Backup route via static with AD 115 (higher than OSPF)\nRouter(config)# ip route 192.168.5.0 255.255.255.0 10.0.2.1 115\n! This route will only appear in the routing table if OSPF loses the route to 192.168.5.0")

    add_h2(doc, "Troubleshooting Routing Issues")
    code_block(doc, "! ── Routing Troubleshooting Commands ────────────────────\nRouter# show ip route                          ! Full routing table\nRouter# show ip route 192.168.2.0              ! Specific route lookup\nRouter# show ip route 192.168.2.0 255.255.255.0 longer-prefixes\nRouter# show ip interface brief               ! Interface status and IPs\nRouter# show interfaces GigabitEthernet0/1    ! Interface details, counters\nRouter# ping 192.168.2.1                      ! Connectivity test (ICMP)\nRouter# ping 192.168.2.1 source 192.168.1.1   ! Ping with specific source\nRouter# traceroute 192.168.3.1               ! Path tracing (hop by hop)\nRouter# traceroute 192.168.3.1 source Loopback0\nRouter# show arp                              ! ARP cache")

    body(doc, "Common Routing Problems and Solutions:")
    make_table(doc,
        ["Symptom", "Probable Cause", "Resolution"],
        [
            ["Route not in table", "Interface down, route not configured, AD too high", "Check interface status, verify ip route command, check AD"],
            ["Ping fails from router", "Missing return route, interface down, ACL blocking", "Check symmetric routing, verify all routes exist in both directions"],
            ["Ping works from router but not from hosts", "Missing default gateway on host, NAT issue", "Set default gateway on hosts, verify NAT config"],
            ["Intermittent connectivity", "Route flapping, duplicate routes with same AD", "Check routing protocol stability, remove duplicate static routes"],
            ["Wrong path being taken", "Incorrect metric, wrong AD, route not specific enough", "Check longest prefix match, adjust AD or metric"],
        ]
    )

    callout(doc, 'lab', '🖥  Lab 6.1 – Multi-Router Static Routing', [
        "Objective: Configure full static routing in a 3-router topology.",
        "",
        "Topology:",
        "  R1 G0/0: 192.168.1.1/24 (LAN1)",
        "  R1 G0/1: 10.0.0.1/30 (WAN R1-R2)",
        "  R2 G0/0: 10.0.0.2/30 (WAN R1-R2)",
        "  R2 G0/1: 10.0.1.1/30 (WAN R2-R3)",
        "  R3 G0/0: 10.0.1.2/30 (WAN R2-R3)",
        "  R3 G0/1: 192.168.3.1/24 (LAN3)",
        "",
        "R1 Static Routes:",
        "  R1(config)# ip route 10.0.1.0 255.255.255.252 10.0.0.2",
        "  R1(config)# ip route 192.168.3.0 255.255.255.0 10.0.0.2",
        "",
        "R2 Static Routes (for both LANs – R2 is in the middle):",
        "  R2(config)# ip route 192.168.1.0 255.255.255.0 10.0.0.1",
        "  R2(config)# ip route 192.168.3.0 255.255.255.0 10.0.1.2",
        "",
        "R3 Static Routes:",
        "  R3(config)# ip route 192.168.1.0 255.255.255.0 10.0.1.1",
        "  R3(config)# ip route 10.0.0.0 255.255.255.252 10.0.1.1",
        "",
        "Verification:",
        "  R1# show ip route → should show S entries for 10.0.1.0 and 192.168.3.0",
        "  PC in LAN1: ping 192.168.3.x (R3's LAN host) → should succeed",
        "  R1# traceroute 192.168.3.1 → should show R2 (10.0.0.2) then R3 (10.0.1.2)",
    ])
    pb(doc)


# ── Chapter 7: Dynamic Routing Protocols ────────────────────

def chapter7(doc):
    add_h1(doc, "Dynamic Routing Protocols (CCNA 3.0)")
    body(doc, "Dynamic routing protocols allow routers to automatically discover networks, share routing information, and update routes when the network topology changes. This eliminates the manual effort of static routing and provides fault-tolerant, adaptive path selection in complex networks.")

    add_h2(doc, "Routing Protocol Classification")
    make_table(doc,
        ["Classification", "Types", "Examples"],
        [
            ["By Scope", "IGP (Interior Gateway Protocol) – within an AS", "OSPF, EIGRP, RIP"],
            ["By Scope", "EGP (Exterior Gateway Protocol) – between ASes", "BGP"],
            ["By Algorithm", "Distance-Vector: sends full or partial routing table to neighbors", "RIPv1, RIPv2, IGRP"],
            ["By Algorithm", "Link-State: sends link-state advertisements; each router builds full topology map", "OSPF, IS-IS"],
            ["By Algorithm", "Hybrid/Advanced: uses distance-vector + link-state characteristics", "EIGRP"],
            ["By IP Version", "Classful: does not send subnet mask in updates", "RIPv1, IGRP"],
            ["By IP Version", "Classless: sends subnet mask; supports VLSM/CIDR", "RIPv2, OSPF, EIGRP, IS-IS, BGP"],
        ]
    )

    add_h2(doc, "RIPv2")
    body(doc, "RIP (Routing Information Protocol) version 2 is a classless distance-vector protocol using hop count as the metric. Maximum hop count is 15 (16 = unreachable). RIPv2 sends full routing table updates every 30 seconds via multicast (224.0.0.9). Despite its simplicity, RIP's slow convergence and limited scalability make it unsuitable for modern enterprise networks. It remains on the CCNA curriculum for foundational understanding.")
    code_block(doc, "! ── RIPv2 Configuration ──────────────────────────────────\nRouter(config)# router rip\nRouter(config-router)# version 2\nRouter(config-router)# no auto-summary              ! Disable automatic summarization\nRouter(config-router)# network 192.168.1.0           ! Classful network statement\nRouter(config-router)# network 10.0.0.0\nRouter(config-router)# passive-interface GigabitEthernet0/0  ! Don't send RIP out LAN\n\n! ── Verification ──────────────────────────────────────────────\nRouter# show ip protocols\nRouter# show ip rip database\nRouter# debug ip rip                                 ! Real-time RIP updates (use carefully)")

    add_h2(doc, "EIGRP – Enhanced Interior Gateway Routing Protocol")
    body(doc, "EIGRP is Cisco's proprietary advanced distance-vector (hybrid) routing protocol. It uses the DUAL (Diffusing Update Algorithm) for loop-free, rapid convergence. EIGRP sends partial updates (only topology changes), uses multicast 224.0.0.10, and supports unequal-cost load balancing.")

    add_h3(doc, "EIGRP Key Concepts")
    make_table(doc,
        ["Term", "Definition"],
        [
            ["Feasible Distance (FD)", "Total metric from local router to destination network (through the successor)"],
            ["Reported Distance (RD)", "Metric advertised by a neighbor (also called Advertised Distance – AD)"],
            ["Successor", "Primary route to a destination; lowest FD; installed in routing table"],
            ["Feasible Successor (FS)", "Backup route meeting the Feasibility Condition; in topology table but not routing table"],
            ["Feasibility Condition", "A neighbor's RD must be less than the local FD of the current successor"],
            ["DUAL", "Diffusing Update Algorithm; guarantees loop-free paths and fast failover to FS"],
        ]
    )
    code_block(doc, "! ── EIGRP Configuration ──────────────────────────────────\nRouter(config)# router eigrp 100                    ! AS number (must match all routers)\nRouter(config-router)# eigrp router-id 1.1.1.1      ! Explicit router ID\nRouter(config-router)# network 192.168.1.0 0.0.0.255  ! Wildcard mask\nRouter(config-router)# network 10.0.0.0 0.0.0.3\nRouter(config-router)# no auto-summary\nRouter(config-router)# passive-interface GigabitEthernet0/0\n\n! ── Verification ──────────────────────────────────────────────\nRouter# show ip eigrp neighbors                      ! Adjacency table\nRouter# show ip eigrp topology                      ! Full EIGRP topology (all routes)\nRouter# show ip eigrp topology all-links            ! Including non-feasible routes\nRouter# show ip route eigrp                        ! Only EIGRP routes in table\nRouter# show ip protocols\nRouter# show ip eigrp interfaces")

    add_h2(doc, "OSPF – Open Shortest Path First")
    body(doc, "OSPF (RFC 2328 for OSPFv2, RFC 5340 for OSPFv3) is the most widely deployed IGP in enterprise networks. It is a link-state protocol using Dijkstra's SPF (Shortest Path First) algorithm to calculate the best loop-free path. OSPF uses areas to scale in large networks and multicast addresses 224.0.0.5 (all OSPF routers) and 224.0.0.6 (DR/BDR).")

    add_h3(doc, "OSPF Single-Area Configuration")
    code_block(doc, "! ── OSPF Single-Area (Area 0) Configuration ─────────────\nRouter(config)# router ospf 1                       ! Process ID (local significance only)\nRouter(config-router)# router-id 1.1.1.1            ! Best practice: explicit router-id\nRouter(config-router)# network 192.168.1.0 0.0.0.255 area 0\nRouter(config-router)# network 10.0.0.0 0.0.0.3 area 0\nRouter(config-router)# passive-interface GigabitEthernet0/0   ! LAN-facing\n\n! ── OR use interface-level OSPF config ──────────────────────\nRouter(config)# interface GigabitEthernet0/1\nRouter(config-if)# ip ospf 1 area 0\nRouter(config-if)# ip ospf cost 10                  ! Manual cost override\n\n! ── OSPF Timers ───────────────────────────────────────────────\nRouter(config-if)# ip ospf hello-interval 10\nRouter(config-if)# ip ospf dead-interval 40\n\n! ── Verification ──────────────────────────────────────────────\nRouter# show ip ospf neighbor\nRouter# show ip ospf database\nRouter# show ip ospf interface GigabitEthernet0/1\nRouter# show ip route ospf\nRouter# show ip ospf")

    add_h3(doc, "OSPF Neighbor States and DR/BDR Election")
    body(doc, "OSPF routers on multi-access networks (Ethernet) elect a Designated Router (DR) and Backup Designated Router (BDR) to reduce OSPF traffic. All other routers (DROther) only form full adjacency with the DR and BDR, not with each other.")
    body(doc, "OSPF Neighbor State Machine: DOWN → INIT → 2-WAY → EXSTART → EXCHANGE → LOADING → FULL. FULL state means the routers have synchronized LSDB (Link-State Database). Between DROther routers, the state stays at 2-WAY (normal — do not troubleshoot this).")
    body(doc, "DR/BDR Election: The router with the highest OSPF interface priority becomes DR (default priority = 1). Tie-breaker is highest router-id. Priority 0 means the router never becomes DR/BDR.")
    code_block(doc, "! ── Set OSPF interface priority ─────────────────────────\nRouter(config)# interface GigabitEthernet0/1\nRouter(config-if)# ip ospf priority 100    ! Higher = more likely to be DR\nRouter(config-if)# ip ospf priority 0      ! Never become DR/BDR")

    add_h3(doc, "OSPF Multi-Area Design")
    body(doc, "Large OSPF deployments use multiple areas to limit LSA flooding and SPF calculations. Area 0 (the backbone area) is mandatory, and all other areas must connect to Area 0 either directly or via virtual links.")
    make_table(doc,
        ["OSPF Router Type", "Description"],
        [
            ["Internal Router", "All interfaces in a single area"],
            ["ABR (Area Border Router)", "Connects two or more OSPF areas; has interfaces in multiple areas"],
            ["ASBR (AS Boundary Router)", "Redistributes routes from external routing protocols into OSPF"],
            ["Backbone Router", "Has at least one interface in Area 0"],
        ]
    )
    make_table(doc,
        ["LSA Type", "Name", "Origin", "Flooding Scope"],
        [
            ["Type 1", "Router LSA", "Every router", "Within originating area"],
            ["Type 2", "Network LSA", "DR on multi-access segment", "Within originating area"],
            ["Type 3", "Summary LSA", "ABR", "Between areas"],
            ["Type 4", "ASBR Summary LSA", "ABR (for ASBR location)", "Between areas"],
            ["Type 5", "External LSA", "ASBR", "Throughout OSPF domain"],
            ["Type 7", "NSSA External LSA", "ASBR in NSSA area", "Within NSSA area; converted to Type 5 at ABR"],
        ]
    )
    code_block(doc, "! ── Multi-Area OSPF Configuration ───────────────────────\n! ABR Router connecting Area 0 and Area 1\nABR(config)# router ospf 1\nABR(config-router)# router-id 2.2.2.2\nABR(config-router)# network 10.0.0.0 0.0.0.3 area 0       ! Toward Area 0\nABR(config-router)# network 172.16.0.0 0.0.255.255 area 1  ! Toward Area 1\n\n! ── Route Summarization on ABR ────────────────────────────\nABR(config-router)# area 1 range 172.16.0.0 255.255.0.0   ! Summarize Area 1 routes\n\n! ── OSPF Troubleshooting ─────────────────────────────────\nRouter# show ip ospf neighbor                             ! Adjacency states\nRouter# show ip ospf database                            ! LSDB contents\nRouter# show ip ospf database router 1.1.1.1             ! Specific router's LSA\nRouter# debug ip ospf events                             ! Real-time OSPF events\nRouter# debug ip ospf adj                               ! Adjacency formation\nRouter# undebug all                                     ! Stop all debugs!")

    callout(doc, 'exam', 'Exam Alert – OSPF Adjacency Requirements', "OSPF neighbors will NOT form adjacency if: Hello/Dead timers don't match, Area IDs don't match, Authentication mismatches, Stub area flags don't match, MTU mismatch (on some platforms), router-id is duplicate. Use 'show ip ospf neighbor' — INIT state means one-way hello; EXSTART/EXCHANGE problems usually indicate MTU or authentication mismatch.")

    callout(doc, 'lab', '🖥  Lab 7.1 – OSPF Single-Area on 3 Routers', [
        "Topology: PC1 -- R1 (area 0) -- R2 (area 0) -- R3 (area 0) -- PC3",
        "All WAN links: 10.0.x.x/30. LANs: 192.168.1.0/24, .2.0/24, .3.0/24",
        "",
        "R1: router ospf 1; router-id 1.1.1.1; network 192.168.1.0 0.0.0.255 area 0; network 10.0.0.0 0.0.0.3 area 0",
        "R2: router ospf 1; router-id 2.2.2.2; network 10.0.0.0 0.0.0.3 area 0; network 10.0.1.0 0.0.0.3 area 0",
        "R3: router ospf 1; router-id 3.3.3.3; network 10.0.1.0 0.0.0.3 area 0; network 192.168.3.0 0.0.0.255 area 0",
        "",
        "Verify adjacency: R1# show ip ospf neighbor → FULL/- state for R2",
        "Verify routing: R1# show ip route → O entries for 192.168.3.0 via 10.0.0.2",
        "Test connectivity: PC1 ping PC3",
    ])
    pb(doc)


# ── Chapter 8: Wireless & WAN ────────────────────────────────

def chapter8(doc):
    add_h1(doc, "Wireless Networks & WAN Technologies (Network+ 2.0 + CCNA 2.0/4.0)")
    body(doc, "Wireless networking is ubiquitous in modern environments. This chapter covers 802.11 standards, wireless security protocols, WAN connectivity options, and VPN technologies. Understanding both wireless and WAN is essential for designing, securing, and troubleshooting complete network infrastructures.")

    add_h2(doc, "IEEE 802.11 Standards")
    make_table(doc,
        ["Standard", "Wi-Fi Gen", "Frequency", "Max Speed", "Channel Width", "Key Feature"],
        [
            ["802.11a", "Wi-Fi 1", "5 GHz", "54 Mbps", "20 MHz", "OFDM; less interference in 5 GHz"],
            ["802.11b", "Wi-Fi 2", "2.4 GHz", "11 Mbps", "22 MHz", "DSSS; first widely adopted standard"],
            ["802.11g", "Wi-Fi 3", "2.4 GHz", "54 Mbps", "20 MHz", "OFDM; backward compatible with 802.11b"],
            ["802.11n", "Wi-Fi 4", "2.4/5 GHz", "600 Mbps", "20/40 MHz", "MIMO; multiple spatial streams"],
            ["802.11ac", "Wi-Fi 5", "5 GHz only", "3.5 Gbps", "Up to 160 MHz", "MU-MIMO; beamforming; 256-QAM"],
            ["802.11ax", "Wi-Fi 6/6E", "2.4/5/6 GHz", "9.6 Gbps", "Up to 160 MHz", "OFDMA; BSS Coloring; WPA3; TWT; ideal for dense environments"],
        ]
    )
    body(doc, "Non-overlapping channels in 2.4 GHz: 1, 6, 11 (only 3 non-overlapping in 20 MHz mode). This is a major limitation of 2.4 GHz — interference is common. The 5 GHz and 6 GHz bands offer many more non-overlapping channels and less interference, making them preferred for high-density deployments.")

    add_h2(doc, "Wireless Security Protocols")
    make_table(doc,
        ["Protocol", "Year", "Encryption", "Key Management", "Status"],
        [
            ["WEP", "1999", "RC4 (40-bit)", "Static pre-shared key", "Broken; do NOT use"],
            ["WPA", "2003", "TKIP (RC4)", "PSK or 802.1X/EAP", "Deprecated; vulnerable"],
            ["WPA2", "2004", "CCMP/AES-128", "PSK (Personal) or 802.1X (Enterprise)", "Current standard; widely deployed"],
            ["WPA3", "2018", "GCMP-256 (192-bit in Enterprise)", "SAE replaces PSK; 802.1X with enhanced EAP", "Recommended for new deployments"],
        ]
    )
    body(doc, "WPA2 Personal (PSK) uses a pre-shared passphrase. All devices on the network share the same password, making it suitable for home and small office use but not for enterprise environments where per-user authentication and revocation are required. WPA2 Enterprise (802.1X) authenticates each user individually using EAP (Extensible Authentication Protocol) and a RADIUS server — essential for corporate wireless networks.")
    body(doc, "802.1X EAP Methods: EAP-TLS (certificate-based, most secure), EAP-PEAP (protected EAP with MS-CHAPv2, common), EAP-TTLS, LEAP (deprecated). The supplicant (client), authenticator (AP or switch), and authentication server (RADIUS) are the three components of 802.1X.")

    add_h2(doc, "Wireless Terminology")
    make_table(doc,
        ["Term", "Definition"],
        [
            ["SSID", "Service Set Identifier – the wireless network name"],
            ["BSSID", "MAC address of the AP radio; identifies a specific AP in a BSS"],
            ["BSS", "Basic Service Set – area covered by a single AP"],
            ["ESS", "Extended Service Set – multiple APs sharing the same SSID for seamless roaming"],
            ["IBSS", "Independent BSS – ad hoc mode (peer-to-peer, no AP)"],
            ["Roaming", "Client moves between APs within an ESS while maintaining connectivity"],
            ["Site Survey", "Assessment of RF environment to plan AP placement and channel assignments"],
            ["CAPWAP", "Control And Provisioning of Wireless Access Points – protocol between AP and WLC"],
            ["WLC", "Wireless LAN Controller – centrally manages multiple APs"],
            ["Lightweight AP", "AP controlled by WLC; most configuration handled by WLC"],
            ["Autonomous AP", "Standalone AP with full configuration; no WLC required"],
        ]
    )

    add_h2(doc, "WAN Technologies")
    body(doc, "WAN technologies connect geographically dispersed sites. The choice of WAN technology depends on bandwidth requirements, latency tolerance, cost, and availability at the site location.")
    make_table(doc,
        ["Technology", "Type", "Typical Speed", "Notes"],
        [
            ["Leased Line (T1/E1)", "Dedicated circuit", "1.5 Mbps / 2 Mbps", "Point-to-point; always available; expensive; declining use"],
            ["T3/E3", "Dedicated circuit", "45 Mbps / 34 Mbps", "High-capacity leased line; data center connectivity"],
            ["MPLS", "Service provider managed", "Variable (10 Mbps – 10 Gbps)", "Label-switched; QoS support; enterprise WAN standard"],
            ["Metro Ethernet", "Ethernet-based WAN", "10 Mbps – 10 Gbps", "Uses fiber; looks like LAN to customer; very popular"],
            ["Cable (DOCSIS)", "Shared coax", "100 Mbps – 2 Gbps download", "Asymmetric; shared medium; home and SMB use"],
            ["DSL / ADSL", "Copper phone line", "1–100 Mbps download", "Asymmetric; distance-limited; being replaced by fiber"],
            ["Fiber (FTTH/FTTX)", "Dedicated fiber", "1 Mbps – 10 Gbps", "Low latency; symmetric options available"],
            ["Satellite", "Wireless WAN", "25–300 Mbps (Starlink)", "High latency (traditional); Starlink LEO has <50ms"],
            ["Cellular (4G/5G)", "Wireless WAN", "10 Mbps – 1 Gbps", "Mobile backup link; growing for primary WAN"],
        ]
    )

    add_h2(doc, "VPN Technologies")
    body(doc, "VPNs (Virtual Private Networks) create encrypted tunnels over public networks (typically the Internet) to securely connect remote sites or users to corporate resources.")

    add_h3(doc, "Site-to-Site IPsec VPN")
    body(doc, "Site-to-site VPNs connect two fixed locations permanently. IPsec (IP Security) provides data encryption (AES), data integrity (SHA), and origin authentication (RSA/PSK). IPsec operates in two phases: IKE Phase 1 establishes a secure management channel (ISAKMP SA). IKE Phase 2 negotiates the IPsec SA for data traffic.")
    body(doc, "IPsec modes: Transport mode (encrypts only payload; used for host-to-host) and Tunnel mode (encrypts entire IP packet; used for site-to-site VPNs). IPsec protocols: AH (Authentication Header – integrity only) and ESP (Encapsulating Security Payload – encryption + integrity; most commonly used).")

    add_h3(doc, "GRE Tunnels")
    body(doc, "GRE (Generic Routing Encapsulation) creates a point-to-point tunnel that can carry any Layer 3 protocol including multicast and routing protocol traffic (IPsec alone cannot carry multicast/routing protocols). GRE is often combined with IPsec for encryption.")
    code_block(doc, "! ── GRE Tunnel Configuration ─────────────────────────────\n! Router R1: Real IP 203.0.113.1, Tunnel IP 172.16.1.1\n! Router R2: Real IP 198.51.100.1, Tunnel IP 172.16.1.2\n\nR1(config)# interface Tunnel0\nR1(config-if)# ip address 172.16.1.1 255.255.255.252\nR1(config-if)# tunnel source GigabitEthernet0/1     ! WAN interface\nR1(config-if)# tunnel destination 198.51.100.1      ! Remote WAN IP\nR1(config-if)# tunnel mode gre ip\nR1(config-if)# no shutdown\n\n! Run OSPF over the tunnel:\nR1(config)# router ospf 1\nR1(config-router)# network 172.16.1.0 0.0.0.3 area 0\nR1(config-router)# network 192.168.1.0 0.0.0.255 area 0")

    add_h3(doc, "Remote Access VPNs")
    body(doc, "Remote access VPNs allow individual users to securely connect to the corporate network from anywhere. SSL/TLS VPNs (e.g., Cisco AnyConnect) work through a web browser or lightweight client, require only HTTPS (port 443), and can traverse firewalls easily. Traditional IPsec VPN clients require a dedicated client and specific UDP ports (IKE: UDP 500, NAT-T: UDP 4500).")

    add_h2(doc, "PPPoE Configuration")
    body(doc, "PPPoE (Point-to-Point Protocol over Ethernet) is commonly used by DSL ISPs to authenticate customers. The router acts as a PPPoE client.")
    code_block(doc, "! ── PPPoE Client Configuration ───────────────────────────\nRouter(config)# interface Dialer0\nRouter(config-if)# ip address negotiated\nRouter(config-if)# encapsulation ppp\nRouter(config-if)# dialer pool 1\nRouter(config-if)# ppp authentication chap pap\nRouter(config-if)# ppp chap hostname user@isp.com\nRouter(config-if)# ppp chap password ISP_Password\nRouter(config-if)# ppp pap sent-username user@isp.com password ISP_Password\nRouter(config-if)# ip nat outside\nRouter(config-if)# no shutdown\n\nRouter(config)# interface GigabitEthernet0/1  ! WAN port connecting to DSL modem\nRouter(config-if)# no ip address\nRouter(config-if)# pppoe enable\nRouter(config-if)# pppoe-client dial-pool-number 1\nRouter(config-if)# no shutdown\n\nRouter(config)# ip route 0.0.0.0 0.0.0.0 Dialer0")

    callout(doc, 'lab', '🖥  Lab 8.1 – Wireless with WPA2 in Packet Tracer', [
        "Topology: Router -- Switch -- Access Point (AP) --- Wireless PC (Laptop)",
        "",
        "NOTE: All passwords in this tutorial are for lab/educational use only.",
        "  Never use example credentials in production. Use a password manager.",
        "",
        "Step 1: Place a Linksys WRT300N wireless router or Cisco AP in workspace.",
        "Step 2: Connect AP to the switch via Ethernet.",
        "Step 3: Click AP → Config tab → Port 1 (or Wireless).",
        "  SSID: CorpWiFi",
        "  Security: WPA2",
        "  Passphrase: [choose a strong unique passphrase for your lab session]",
        "",
        "Step 4: Add a Laptop to workspace.",
        "  Click Laptop → Physical tab → Add wireless NIC card (PT-LAPTOP-NM-1W).",
        "Step 5: Click Laptop → Desktop → PC Wireless.",
        "  Connect to SSID 'CorpWiFi' with WPA2 passphrase.",
        "",
        "Step 6: Configure DHCP on the router for the wireless segment.",
        "Step 7: Verify laptop gets DHCP IP and can ping the router.",
        "",
        "Real-World Tip: In production, use a RADIUS server for WPA2-Enterprise (802.1X).",
        "  This allows per-user authentication and supports certificate-based EAP-TLS.",
    ])
    pb(doc)


# ── Chapter 9: Network Security Fundamentals ─────────────────

def chapter9(doc):
    add_h1(doc, "Network Security Fundamentals (Network+ 4.0 + CCNA 5.0)")
    body(doc, "Security is no longer an afterthought — it is integral to every layer of network design. This chapter covers AAA, Access Control Lists, Layer 2 security features, common threats, and firewall types. The ability to implement and troubleshoot network security controls is a core competency for both Network+ and CCNA certified professionals.")

    add_h2(doc, "AAA – Authentication, Authorization, Accounting")
    body(doc, "AAA is the framework for controlling access to network resources:")
    bullet(doc, "Authentication: Who are you? Verifies identity via username/password, certificates, biometrics, or tokens.")
    bullet(doc, "Authorization: What can you do? Determines privilege levels and accessible resources after authentication.")
    bullet(doc, "Accounting: What did you do? Logs user activity, commands executed, session duration — critical for audit trails and compliance.")

    make_table(doc,
        ["Feature", "RADIUS", "TACACS+"],
        [
            ["Developer", "Open standard (RFC 2865)", "Cisco proprietary (now open)"],
            ["Transport", "UDP 1812 (auth), 1813 (accounting)", "TCP 49"],
            ["Encryption", "Encrypts password only", "Encrypts entire payload"],
            ["AAA Separation", "Combines auth and authorization", "Separates auth, authorization, accounting"],
            ["Command Authorization", "No (not supported natively)", "Yes – per-command authorization"],
            ["Common Use", "Network access (VPN, Wi-Fi, 802.1X)", "Device administration (router/switch login)"],
        ]
    )
    code_block(doc, "! ── AAA with TACACS+ on Cisco IOS ──────────────────────\nRouter(config)# aaa new-model\nRouter(config)# tacacs server TACACS_SRV\nRouter(config-server-tacacs)# address ipv4 192.168.1.100\nRouter(config-server-tacacs)# key TacacsKey123!\nRouter(config-server-tacacs)# exit\n\nRouter(config)# aaa authentication login default group tacacs+ local\nRouter(config)# aaa authorization exec default group tacacs+ local\nRouter(config)# aaa accounting exec default start-stop group tacacs+\nRouter(config)# aaa accounting commands 15 default start-stop group tacacs+")

    add_h2(doc, "Access Control Lists (ACLs)")
    body(doc, "ACLs are ordered lists of permit or deny statements that filter traffic based on packet header fields. A router processes ACL statements sequentially from top to bottom and stops at the first match. If no statement matches, the implicit 'deny any' at the end blocks the packet. This means: if you forget to permit something, it will be denied.")

    add_h3(doc, "Standard ACLs (numbered 1-99, named)")
    body(doc, "Standard ACLs filter traffic based on the source IP address only. Because they only examine the source, they should be applied as close to the destination as possible (to avoid blocking legitimate traffic earlier in the path).")
    code_block(doc, "! ── Standard ACL – Numbered ─────────────────────────────\nRouter(config)# access-list 10 permit 192.168.1.0 0.0.0.255  ! Permit all of 192.168.1.0/24\nRouter(config)# access-list 10 deny any                       ! Explicit deny (implicit anyway)\n\n! Apply to interface (inbound or outbound)\nRouter(config)# interface GigabitEthernet0/1\nRouter(config-if)# ip access-group 10 out\n\n! ── Standard ACL – Named ─────────────────────────────────────\nRouter(config)# ip access-list standard ALLOW_HR\nRouter(config-std-nacl)# permit 10.10.1.0 0.0.0.255\nRouter(config-std-nacl)# deny any log\nRouter(config)# interface GigabitEthernet0/0\nRouter(config-if)# ip access-group ALLOW_HR in")

    add_h3(doc, "Extended ACLs (numbered 100-199, named)")
    body(doc, "Extended ACLs can filter on source IP, destination IP, protocol (TCP/UDP/ICMP/etc.), and source/destination port numbers. They provide much more granular control. Extended ACLs should be placed as close to the source as possible (to drop unwanted traffic early).")
    code_block(doc, "! ── Extended ACL – Numbered ─────────────────────────────\n! Permit HTTP from 192.168.1.0/24 to any\nRouter(config)# access-list 100 permit tcp 192.168.1.0 0.0.0.255 any eq 80\n! Permit HTTPS from 192.168.1.0/24 to any\nRouter(config)# access-list 100 permit tcp 192.168.1.0 0.0.0.255 any eq 443\n! Permit DNS from 192.168.1.0/24 to DNS server\nRouter(config)# access-list 100 permit udp 192.168.1.0 0.0.0.255 host 8.8.8.8 eq 53\n! Deny all telnet\nRouter(config)# access-list 100 deny tcp any any eq 23\n! Permit ICMP (ping)\nRouter(config)# access-list 100 permit icmp 192.168.1.0 0.0.0.255 any\n! Implicit deny all\nRouter(config)# access-list 100 deny ip any any log\n\nRouter(config)# interface GigabitEthernet0/0\nRouter(config-if)# ip access-group 100 in\n\n! ── Extended ACL – Named ─────────────────────────────────────\nRouter(config)# ip access-list extended BLOCK_TELNET\nRouter(config-ext-nacl)# 10 deny tcp any any eq 23\nRouter(config-ext-nacl)# 20 permit ip any any\n\n! ── ACL Verification ──────────────────────────────────────────\nRouter# show access-lists\nRouter# show ip access-lists\nRouter# show ip interface GigabitEthernet0/0   ! Shows which ACL applied to interface\nRouter# show running-config | include access-list")

    callout(doc, 'exam', 'ACL Placement Rule', "Standard ACLs: place CLOSE TO DESTINATION (they only match source, so placing near source could block too broadly). Extended ACLs: place CLOSE TO SOURCE (they match source+destination, so you can be specific and drop traffic early, saving bandwidth).")

    add_h2(doc, "DHCP Snooping")
    body(doc, "DHCP snooping is a Layer 2 security feature that prevents rogue DHCP servers from assigning IP addresses to clients. The switch classifies ports as trusted (uplinks to legitimate DHCP servers) or untrusted (client ports). DHCP OFFER and ACK messages from untrusted ports are dropped.")
    code_block(doc, "! ── DHCP Snooping Configuration ─────────────────────────\nSW1(config)# ip dhcp snooping\nSW1(config)# ip dhcp snooping vlan 10,20,30\nSW1(config)# no ip dhcp snooping information option   ! For Cisco-Cisco environments\n\n! Trust only the uplink port toward the legitimate DHCP server\nSW1(config)# interface GigabitEthernet0/1   ! Uplink to distribution switch\nSW1(config-if)# ip dhcp snooping trust\n\n! All access ports are untrusted by default\n! Optionally rate-limit DHCP on untrusted ports:\nSW1(config)# interface FastEthernet0/1\nSW1(config-if)# ip dhcp snooping limit rate 10   ! Max 10 DHCP pkts/sec\n\n! ── Verification ──────────────────────────────────────────────\nSW1# show ip dhcp snooping\nSW1# show ip dhcp snooping binding\nSW1# show ip dhcp snooping statistics")

    add_h2(doc, "Dynamic ARP Inspection (DAI)")
    body(doc, "DAI prevents ARP spoofing and ARP poisoning attacks. It validates ARP packets against the DHCP snooping binding table (or static ARP ACLs). ARP replies on untrusted ports are validated — if the MAC/IP combination does not match a DHCP snooping binding, the ARP packet is dropped.")
    code_block(doc, "! ── DAI Configuration ────────────────────────────────────\nSW1(config)# ip arp inspection vlan 10,20,30\nSW1(config)# interface GigabitEthernet0/1       ! Trust uplink\nSW1(config-if)# ip arp inspection trust\n\n! ── For hosts with static IPs (no DHCP binding) ─────────────\nSW1(config)# arp access-list STATIC_ARP\nSW1(config-arp-nacl)# permit ip host 192.168.1.50 mac host aaaa.bbbb.cccc\nSW1(config)# ip arp inspection filter STATIC_ARP vlan 10\n\n! ── Verification ──────────────────────────────────────────────\nSW1# show ip arp inspection\nSW1# show ip arp inspection vlan 10\nSW1# show ip arp inspection statistics")

    add_h2(doc, "Common Network Threats")
    make_table(doc,
        ["Threat", "Description", "Mitigation"],
        [
            ["MAC Flooding", "Attacker floods switch with fake MACs, filling CAM table; switch then floods all traffic", "Port security, 802.1X"],
            ["VLAN Hopping", "Switch spoofing: attacker sends 802.1Q-tagged frames to access another VLAN", "Disable auto-trunking, change native VLAN, use dedicated native VLAN"],
            ["Rogue DHCP", "Attacker's DHCP server assigns wrong gateway/DNS, enabling MITM", "DHCP Snooping"],
            ["ARP Poisoning", "Attacker sends fake ARP replies to associate their MAC with another's IP", "Dynamic ARP Inspection (DAI)"],
            ["IP Spoofing", "Attacker uses fake source IP to bypass ACLs or impersonate trusted hosts", "uRPF, ingress filtering, ACLs"],
            ["DoS/DDoS", "Overwhelms device/link with traffic to deny service to legitimate users", "IPS, rate limiting, blackholing, ISP-level scrubbing"],
            ["Man-in-the-Middle", "Intercepts communication between two parties; often via ARP poisoning", "Encryption (TLS), DAI, 802.1X"],
            ["Social Engineering", "Psychological manipulation to trick users into revealing credentials", "Security awareness training, MFA"],
        ]
    )

    add_h2(doc, "IDS vs IPS")
    body(doc, "Intrusion Detection System (IDS): Passive/promiscuous mode. Monitors a copy of network traffic (via SPAN port or network tap). Generates alerts when suspicious patterns (signatures) are detected but does NOT block traffic. Suitable for forensic analysis without impacting network performance. Intrusion Prevention System (IPS): Inline mode. Traffic passes through the IPS device. When a threat is detected, the IPS can drop the packet, reset the connection, or quarantine the host. Impacts all traffic (potential bottleneck). Next-Generation IPS (NGIPS) adds application awareness, user identification, and threat intelligence.")

    add_h2(doc, "Firewall Types")
    make_table(doc,
        ["Type", "OSI Layer", "Function", "Limitations"],
        [
            ["Packet Filter", "Layer 3-4", "Filter by source/dest IP, port, protocol based on static rules", "Stateless; cannot track connection state; easily bypassed"],
            ["Stateful Firewall", "Layer 3-4", "Tracks connection state table; allows return traffic automatically", "Cannot inspect application layer payloads"],
            ["Application-Layer (Proxy)", "Layer 7", "Understands application protocols; deep inspection", "Performance impact; single point of failure"],
            ["NGFW (Next-Gen)", "Layers 2-7", "Stateful + IPS + application awareness + user identity + URL filtering + TLS inspection", "Higher cost; complex configuration"],
        ]
    )

    callout(doc, 'lab', '🖥  Lab 9 – ACL and DHCP Snooping', [
        "Lab 9.1: Configure standard and extended ACLs on a 3-router topology.",
        "  Task A: Permit only VLAN 10 hosts (10.10.1.0/24) to access the server (10.10.100.5).",
        "  Task B: Block Telnet (port 23) from all hosts; permit HTTP and HTTPS.",
        "  Task C: Apply ACLs to correct interfaces; test with ping and browser simulation.",
        "",
        "Lab 9.2: DHCP Snooping and DAI on access switch.",
        "  Step 1: Enable DHCP snooping on VLAN 10.",
        "  Step 2: Trust only the uplink port Gi0/1.",
        "  Step 3: Add a 'rogue' DHCP server PC on an access port — verify it cannot serve IPs.",
        "  Step 4: Enable DAI on VLAN 10; verify legitimate ARP works, forged ARPs are dropped.",
        "  Verify: SW1# show ip dhcp snooping binding  →  only legitimate leases appear.",
    ])
    pb(doc)


# ── Chapter 10: Network Operations, Automation & Programmability ─

def chapter10(doc):
    add_h1(doc, "Network Operations, Automation & Programmability (CCNA 6.0 + Network+ 3.0)")
    body(doc, "Modern network operations increasingly rely on automation, programmability, and centralized management. This chapter covers the monitoring tools, automation frameworks, and programmability concepts that are shaping the future of networking — and are tested on both the CCNA and Network+ exams.")

    add_h2(doc, "SNMP Configuration")
    code_block(doc, "! ── SNMPv2c Configuration ─────────────────────────────\nRouter(config)# snmp-server community PUBLIC123 RO     ! Read-only community string\nRouter(config)# snmp-server community PRIVATE456 RW    ! Read-write (use with caution)\nRouter(config)# snmp-server location 'Data Center Rack 12'\nRouter(config)# snmp-server contact noc@company.com\nRouter(config)# snmp-server host 192.168.100.50 traps PUBLIC123  ! Send traps to NMS\nRouter(config)# snmp-server enable traps\n\n! ── SNMPv3 (secure – recommended) ────────────────────────\nRouter(config)# snmp-server group NETOPS v3 priv\nRouter(config)# snmp-server user snmpuser NETOPS v3 auth sha AuthPass@123 priv aes 128 PrivPass@123\nRouter(config)# snmp-server host 192.168.100.50 version 3 priv snmpuser\n\n! ── Verification ──────────────────────────────────────────────\nRouter# show snmp\nRouter# show snmp community\nRouter# show snmp user")

    add_h2(doc, "IP SLA – Proactive Network Monitoring")
    body(doc, "IP SLA (Service Level Agreement) allows Cisco routers to actively generate and measure synthetic test traffic to proactively monitor network performance metrics such as latency, jitter, and packet loss — without requiring a separate probe device.")
    code_block(doc, "! ── IP SLA ICMP Echo ─────────────────────────────────────\nRouter(config)# ip sla 1\nRouter(config-ip-sla)# icmp-echo 8.8.8.8 source-interface GigabitEthernet0/1\nRouter(config-ip-sla-echo)# frequency 30        ! Test every 30 seconds\nRouter(config-ip-sla-echo)# timeout 5000        ! 5 second timeout\nRouter(config-ip-sla-echo)# exit\nRouter(config)# ip sla schedule 1 start-time now life forever\n\n! ── Use with tracking for floating static route ──────────────\nRouter(config)# track 1 ip sla 1 reachability\nRouter(config)# ip route 0.0.0.0 0.0.0.0 203.0.113.1 track 1  ! Primary\nRouter(config)# ip route 0.0.0.0 0.0.0.0 198.51.100.1 5       ! Floating backup\n\n! ── Verification ──────────────────────────────────────────────\nRouter# show ip sla statistics\nRouter# show ip sla configuration\nRouter# show track 1")

    add_h2(doc, "CDP and LLDP")
    body(doc, "CDP (Cisco Discovery Protocol) and LLDP (Link Layer Discovery Protocol – IEEE 802.1AB) are Layer 2 neighbor discovery protocols. They advertise device information (hostname, IP, capabilities, interface) to directly connected devices.")
    code_block(doc, "! ── CDP ─────────────────────────────────────────────────\nRouter# show cdp neighbors             ! Summary: device, port, platform\nRouter# show cdp neighbors detail      ! Detailed: IP address, IOS version\nRouter# show cdp entry R2             ! Specific neighbor details\n\n! Disable CDP on an interface (security best practice on user-facing ports)\nRouter(config)# interface GigabitEthernet0/0\nRouter(config-if)# no cdp enable\n\n! ── LLDP ─────────────────────────────────────────────────────\nRouter(config)# lldp run               ! Enable LLDP globally (off by default)\nRouter# show lldp neighbors\nRouter# show lldp neighbors detail")

    add_h2(doc, "Network Automation")
    body(doc, "Traditional network management is manual, error-prone, and slow to scale. Automation reduces human error, accelerates deployments, and enables consistent configuration across hundreds of devices. Key benefits: faster change management, reduced errors, compliance enforcement, self-healing capabilities.")
    make_table(doc,
        ["Tool", "Type", "Language", "Use Case"],
        [
            ["Ansible", "Agentless automation", "YAML playbooks", "Configuration management, device provisioning, zero-touch deployment"],
            ["Netmiko", "Python library", "Python", "SSH to network devices, run commands, parse output"],
            ["Paramiko", "Python library", "Python", "Low-level SSH library; basis for Netmiko"],
            ["NAPALM", "Python library", "Python", "Network Automation and Programmability Abstraction Layer with Multivendor support"],
            ["Nornir", "Python framework", "Python", "Parallel task execution for network automation"],
            ["Terraform", "Infrastructure as Code", "HCL", "Cloud and network resource provisioning"],
            ["Chef/Puppet", "Agent-based", "Ruby DSL", "Configuration management; less common in networking"],
        ]
    )

    add_h2(doc, "Python for Networking – Netmiko Example")
    body(doc, "Netmiko is the most popular Python library for SSH-based network device management. It abstracts the complexity of SSH sessions and provides a simple API for sending commands and receiving output.")
    code_block(doc, "#!/usr/bin/env python3\n# connect_cisco.py – SSH to Cisco IOS and retrieve interface status\nfrom netmiko import ConnectHandler\nimport json\n\n# Device connection parameters\ndevice = {\n    'device_type': 'cisco_ios',\n    'host': '192.168.1.1',\n    'username': 'admin',\n    'password': 'Admin@Pass1!',\n    'secret': 'Cisco@Enable1!',   # enable secret\n    'port': 22,\n    'timeout': 30,\n}\n\ntry:\n    # Establish SSH connection\n    print(f\"Connecting to {device['host']}...\")\n    connection = ConnectHandler(**device)\n    connection.enable()   # enter privileged EXEC mode\n\n    # Execute commands\n    output_interfaces = connection.send_command('show ip interface brief')\n    output_version    = connection.send_command('show version')\n    output_route      = connection.send_command('show ip route summary')\n\n    print(\"=\" * 60)\n    print(\"INTERFACE STATUS:\")\n    print(output_interfaces)\n    print(\"=\" * 60)\n    print(\"ROUTING TABLE SUMMARY:\")\n    print(output_route)\n\n    # Send configuration commands\n    config_commands = [\n        'interface Loopback100',\n        'ip address 10.100.100.1 255.255.255.255',\n        'description Configured by Python automation',\n        'no shutdown',\n    ]\n    config_output = connection.send_config_set(config_commands)\n    print(\"Configuration applied:\")\n    print(config_output)\n\n    # Save configuration\n    connection.save_config()\n    print(\"Configuration saved.\")\n\n    connection.disconnect()\n    print(\"Disconnected.\")\n\nexcept Exception as e:\n    print(f\"Error connecting: {e}\")")

    add_h2(doc, "REST APIs in Networking")
    body(doc, "REST (Representational State Transfer) APIs enable programmatic interaction with network devices and controllers using standard HTTP methods over JSON or XML data formats. Modern networking platforms like Cisco DNA Center, Meraki, and Catalyst Center expose REST APIs for automation.")
    make_table(doc,
        ["HTTP Method", "CRUD Operation", "Description"],
        [
            ["GET", "Read", "Retrieve a resource or list of resources"],
            ["POST", "Create", "Create a new resource"],
            ["PUT", "Update (full)", "Replace an existing resource entirely"],
            ["PATCH", "Update (partial)", "Partially update an existing resource"],
            ["DELETE", "Delete", "Remove a resource"],
        ]
    )
    code_block(doc, "#!/usr/bin/env python3\n# api_example.py – REST API call to Cisco DNA Center\nimport requests\nimport json\nrequests.packages.urllib3.disable_warnings()\n\nDNAC_HOST = 'https://sandboxdnac.cisco.com'\nUSERNAME = 'devnetuser'\nPASSWORD = 'Cisco123!'\n\n# Step 1: Authenticate and get token\nauth_url = f'{DNAC_HOST}/dna/system/api/v1/auth/token'\nresponse = requests.post(\n    auth_url,\n    auth=(USERNAME, PASSWORD),\n    headers={'Content-Type': 'application/json'},\n    verify=False\n)\ntoken = response.json()['Token']\nprint(f'Authentication successful. Token: {token[:20]}...')\n\n# Step 2: Get all network devices\ndevices_url = f'{DNAC_HOST}/dna/intent/api/v1/network-device'\nheaders = {\n    'X-Auth-Token': token,\n    'Content-Type': 'application/json'\n}\ndevices_response = requests.get(devices_url, headers=headers, verify=False)\ndevices = devices_response.json()['response']\n\nprint(f'\\nTotal devices: {len(devices)}')\nfor device in devices[:5]:  # Show first 5\n    print(f\"  Hostname: {device.get('hostname')} | IP: {device.get('managementIpAddress')} | Type: {device.get('type')}\")")

    add_h2(doc, "Ansible for Network Automation")
    body(doc, "Ansible is an agentless automation tool that uses SSH to connect to devices and YAML playbooks to define desired configuration states. It requires no software on managed devices, making it ideal for network automation.")
    code_block(doc, "# inventory.yml – Define managed devices\nall:\n  hosts:\n    R1:\n      ansible_host: 192.168.1.1\n      ansible_user: admin\n      ansible_password: Admin@Pass1!\n      ansible_network_os: ios\n      ansible_connection: network_cli\n      ansible_become: yes\n      ansible_become_method: enable\n      ansible_become_pass: Cisco@Enable1!\n    SW1:\n      ansible_host: 192.168.1.10\n      ansible_user: admin\n      ansible_password: Admin@Pass1!\n      ansible_network_os: ios\n      ansible_connection: network_cli\n\n---\n# configure_vlans.yml – Ansible Playbook\n- name: Configure VLANs on Cisco Switches\n  hosts: SW1\n  gather_facts: no\n  tasks:\n    - name: Create VLANs\n      cisco.ios.ios_vlans:\n        config:\n          - vlan_id: 10\n            name: HR\n          - vlan_id: 20\n            name: Engineering\n          - vlan_id: 30\n            name: Sales\n        state: merged\n\n    - name: Show VLAN configuration\n      cisco.ios.ios_command:\n        commands: show vlan brief\n      register: vlan_output\n\n    - name: Print VLAN output\n      debug:\n        var: vlan_output.stdout_lines\n\n# Run with: ansible-playbook -i inventory.yml configure_vlans.yml")

    add_h2(doc, "SDN – Software-Defined Networking")
    body(doc, "SDN separates the network's control plane (the intelligence that decides where traffic goes) from the data plane (the hardware that actually forwards packets). In traditional networking, every device has its own control plane. In SDN, a centralized controller makes forwarding decisions and programs the data plane of all devices via southbound APIs (e.g., OpenFlow, NETCONF, RESTCONF).")
    make_table(doc,
        ["Plane", "Function", "Traditional", "SDN"],
        [
            ["Management Plane", "Device management interface", "CLI, SNMP, web GUI per device", "Centralized dashboard (DNA Center)"],
            ["Control Plane", "Routing/forwarding decisions", "Distributed (each device runs OSPF, STP, etc.)", "Centralized controller (SDN controller)"],
            ["Data Plane", "Actual packet forwarding", "ASIC hardware forwarding table", "ASIC hardware; programmed by controller"],
        ]
    )

    body(doc, "Cisco DNA Center (Cisco Catalyst Center) is Cisco's SDN controller and network management platform. It provides intent-based networking: the administrator defines the intent (what the network should do), and DNA Center translates that intent into specific device configurations across the entire network. Features include: network discovery and inventory, automated provisioning, software image management (SWIM), assurance (real-time analytics), and REST API for integration.")

    callout(doc, 'tip', 'CCNA Exam Note on Automation', "The CCNA 200-301 exam covers automation and programmability conceptually, not deep coding. You should understand: what Ansible, Python, and REST APIs do; the difference between data/control/management planes; SDN concepts; JSON data format; and the difference between controller-based and traditional networking. You will NOT be asked to write complex Python code, but may see code snippets and be asked what they do.")
    pb(doc)


# ── Chapter 11: Comprehensive Practical Labs ─────────────────

def lab_header(doc, num, title, objective, topology, prereqs):
    add_h2_raw(doc, f"Lab {num}: {title}")
    body(doc, f"Objective: {objective}")
    body(doc, f"Topology: {topology}")
    body(doc, f"Prerequisites: {prereqs}")

def chapter11(doc):
    add_h1(doc, "Comprehensive Practical Labs & Real-Life Scenarios")
    body(doc, "This chapter contains 15 complete, real-world networking labs. Each lab builds on skills from previous chapters and reflects scenarios encountered in enterprise network environments. Complete each lab from scratch, verify your configuration, and review the troubleshooting checklist before moving on. These labs form the practical foundation for passing both the Network+ and CCNA exams.")

    # Lab 1
    lab_header(doc, 1, "SOHO Network Setup",
        "Build and configure a complete small office/home office network with WAN access, DHCP, NAT, wireless, and basic security.",
        "ISP Router (203.0.113.1/30) -- SOHO Router G0/1(203.0.113.2/30) / G0/0(192.168.1.1/24) -- 2960 Switch -- PC1, PC2, Printer | Switch -- Wireless AP -- Laptop",
        "Chapter 1-4 completed; Packet Tracer 8.x")
    code_block(doc, "! ── SOHO Router Configuration ────────────────────────────\nhostname SOHO-R1\nno ip domain-lookup\nenable secret Cisco@SOHO!\nservice password-encryption\n\n! WAN Interface\ninterface GigabitEthernet0/1\n ip address 203.0.113.2 255.255.255.252\n ip nat outside\n no shutdown\n\n! LAN Interface\ninterface GigabitEthernet0/0\n ip address 192.168.1.1 255.255.255.0\n ip nat inside\n no shutdown\n\n! DHCP\nip dhcp excluded-address 192.168.1.1 192.168.1.20\nip dhcp pool HOME\n network 192.168.1.0 255.255.255.0\n default-router 192.168.1.1\n dns-server 8.8.8.8 8.8.4.4\n lease 1\n\n! NAT Overload (PAT)\naccess-list 1 permit 192.168.1.0 0.0.0.255\nip nat inside source list 1 interface GigabitEthernet0/1 overload\n\n! Default Route\nip route 0.0.0.0 0.0.0.0 203.0.113.1\n\n! Basic ACL – block inbound unsolicited traffic\nip access-list extended WAN_IN\n permit established\n permit icmp any any echo-reply\n deny ip any any log\ninterface GigabitEthernet0/1\n ip access-group WAN_IN in")
    callout(doc, 'tip', 'Real-World Tip', "In production SOHO environments, always change the default admin credentials on wireless routers. Use WPA3 Personal if your devices support it. Enable firewall features on the router and keep firmware updated automatically. Segment IoT devices onto a separate SSID and VLAN.")
    body(doc, "Verification Commands:")
    code_block(doc, "Router# show ip dhcp binding\nRouter# show ip nat translations\nRouter# ping 203.0.113.1           ! Test WAN connectivity\nPC> ping 8.8.8.8                   ! Test Internet access from PC")
    body(doc, "Troubleshooting Checklist:")
    bullet(doc, "No DHCP address on PC: Check excluded range, pool network, and that interface is up")
    bullet(doc, "Cannot ping ISP router: Check WAN IP and gateway; verify ip nat outside on G0/1")
    bullet(doc, "Can ping ISP but not Internet: Check default route; verify NAT ACL and overload config")
    bullet(doc, "Wireless client cannot connect: Verify SSID and WPA2 passphrase match; check AP DHCP/relay")

    # Lab 2
    lab_header(doc, 2, "Enterprise Campus Network",
        "Design and configure a complete enterprise campus network with Layer 3 switching, VLANs, OSPF, and inter-VLAN routing.",
        "Internet Router -- Core L3 Switch (multilayer) -- 2x Distribution Switches -- 4x Access Switches -- End hosts",
        "Chapters 1-7; familiarity with L3 switches")
    code_block(doc, "! ── Core L3 Switch ───────────────────────────────────────\nhostname CORE-SW\nip routing\nvlan 10\n name HR\nvlan 20\n name Engineering\nvlan 30\n name Sales\nvlan 40\n name Management\n\ninterface Vlan10\n ip address 10.10.10.1 255.255.255.0\ninterface Vlan20\n ip address 10.10.20.1 255.255.255.0\ninterface Vlan30\n ip address 10.10.30.1 255.255.255.0\ninterface Vlan40\n ip address 10.10.40.1 255.255.255.0\n\n! OSPF on L3 switch\nrouter ospf 1\n router-id 10.0.0.1\n network 10.10.10.0 0.0.0.255 area 0\n network 10.10.20.0 0.0.0.255 area 0\n network 10.10.30.0 0.0.0.255 area 0\n network 10.10.40.0 0.0.0.255 area 0\n\n! Access Switch – VLAN assignment\ninterface FastEthernet0/1\n switchport mode access\n switchport access vlan 10\ninterface FastEthernet0/2\n switchport mode access\n switchport access vlan 20\n! Trunk to distribution\ninterface GigabitEthernet0/1\n switchport trunk encapsulation dot1q\n switchport mode trunk\n switchport trunk allowed vlan 10,20,30,40")

    # Lab 3
    lab_header(doc, 3, "Branch Office with Site-to-Site VPN",
        "Connect HQ and branch office using GRE tunnel with OSPF routing and IPsec encryption.",
        "HQ Router (203.0.113.10/30) -- Internet -- Branch Router (198.51.100.10/30) | HQ LAN: 10.1.0.0/24 | Branch LAN: 10.2.0.0/24",
        "Chapter 7, 8; understanding of tunnels")
    code_block(doc, "! ── HQ Router ────────────────────────────────────────────\nhostname HQ-R1\ninterface GigabitEthernet0/1\n ip address 203.0.113.10 255.255.255.252\n no shutdown\ninterface GigabitEthernet0/0\n ip address 10.1.0.1 255.255.255.0\n no shutdown\nip route 0.0.0.0 0.0.0.0 203.0.113.9\n\ninterface Tunnel10\n ip address 172.16.10.1 255.255.255.252\n tunnel source GigabitEthernet0/1\n tunnel destination 198.51.100.10\n tunnel mode gre ip\n no shutdown\n\nrouter ospf 1\n router-id 1.1.1.1\n network 10.1.0.0 0.0.0.255 area 0\n network 172.16.10.0 0.0.0.3 area 0\n\n! ── Branch Router (mirror config) ───────────────────────────\nhostname BRANCH-R1\ninterface GigabitEthernet0/1\n ip address 198.51.100.10 255.255.255.252\n no shutdown\ninterface GigabitEthernet0/0\n ip address 10.2.0.1 255.255.255.0\n no shutdown\nip route 0.0.0.0 0.0.0.0 198.51.100.9\n\ninterface Tunnel10\n ip address 172.16.10.2 255.255.255.252\n tunnel source GigabitEthernet0/1\n tunnel destination 203.0.113.10\n tunnel mode gre ip\n no shutdown\n\nrouter ospf 1\n router-id 2.2.2.2\n network 10.2.0.0 0.0.0.255 area 0\n network 172.16.10.0 0.0.0.3 area 0")

    # Lab 4
    lab_header(doc, 4, "Redundant Network with STP and EtherChannel",
        "Configure redundant dual uplinks between switches using EtherChannel and RSTP for fast failover.",
        "SW1 -- EtherChannel (Gi0/1 + Gi0/2) -- SW2; both connected to L3 core; access PCs on SW1 and SW2",
        "Chapter 5")
    code_block(doc, "! ── SW1 EtherChannel (LACP) ─────────────────────────────\nhostname SW1\nspanning-tree mode rapid-pvst\nspanning-tree vlan 10 root primary\n\ninterface range GigabitEthernet0/1 - 2\n channel-group 1 mode active\n no shutdown\n\ninterface Port-channel1\n switchport trunk encapsulation dot1q\n switchport mode trunk\n switchport trunk native vlan 99\n switchport trunk allowed vlan 10,20,30,99\n no shutdown\n\n! ── SW2 EtherChannel (LACP) ─────────────────────────────────\nhostname SW2\nspanning-tree mode rapid-pvst\nspanning-tree vlan 10 root secondary\n\ninterface range GigabitEthernet0/1 - 2\n channel-group 1 mode active\n no shutdown\n\ninterface Port-channel1\n switchport trunk encapsulation dot1q\n switchport mode trunk\n switchport trunk native vlan 99\n switchport trunk allowed vlan 10,20,30,99\n\n! Verification\n! SW1# show etherchannel summary   → SU flags on Po1 (success)\n! SW1# show spanning-tree vlan 10  → Po1 is Root Port or Designated")

    # Lab 5
    lab_header(doc, 5, "DHCP Snooping and ARP Inspection",
        "Implement Layer 2 security controls to prevent rogue DHCP and ARP poisoning attacks.",
        "Access Switch -- Distribution Switch -- DHCP Server (192.168.1.100); PCs on Access Switch",
        "Chapter 9")
    code_block(doc, "! ── Access Switch: DHCP Snooping + DAI ──────────────────\nhostname ACC-SW1\n\n! DHCP Snooping\nip dhcp snooping\nip dhcp snooping vlan 10,20\nno ip dhcp snooping information option\n\ninterface GigabitEthernet0/1   ! Uplink to dist switch (trusted)\n ip dhcp snooping trust\n ip arp inspection trust\n\ninterface range FastEthernet0/1 - 24  ! Access ports (untrusted)\n ip dhcp snooping limit rate 15\n\n! Dynamic ARP Inspection\nip arp inspection vlan 10,20\n\n! Verification\n! show ip dhcp snooping\n! show ip dhcp snooping binding\n! show ip arp inspection vlan 10\n! show ip arp inspection statistics")

    # Lab 6
    lab_header(doc, 6, "Standard and Extended ACL Lab",
        "Configure and test both standard and extended ACLs to control traffic flow in a multi-router network.",
        "PC1(192.168.1.x) -- R1 -- R2 -- R3 -- Server(10.10.100.5); PC2(192.168.2.x) connected to R2",
        "Chapter 9")
    code_block(doc, "! ── Extended ACL: Allow only HTTP/HTTPS from PC1 to Server ─\nR1(config)# ip access-list extended PC1_TO_SERVER\nR1(config-ext-nacl)# permit tcp 192.168.1.0 0.0.0.255 host 10.10.100.5 eq 80\nR1(config-ext-nacl)# permit tcp 192.168.1.0 0.0.0.255 host 10.10.100.5 eq 443\nR1(config-ext-nacl)# permit icmp 192.168.1.0 0.0.0.255 host 10.10.100.5\nR1(config-ext-nacl)# deny ip any any log\nR1(config)# interface GigabitEthernet0/0\nR1(config-if)# ip access-group PC1_TO_SERVER in\n\n! Standard ACL: Allow only PC2 subnet through R2 toward server\nR2(config)# access-list 25 permit 192.168.2.0 0.0.0.255\nR2(config)# interface GigabitEthernet0/2  ! Toward server\nR2(config-if)# ip access-group 25 out\n\n! Test: PC1 ping Server (should work); PC1 telnet Server (should fail)")

    # Lab 7
    lab_header(doc, 7, "OSPF Multi-Area Lab",
        "Configure OSPF with 3 areas (0, 1, 2), configure ABRs, and implement route summarization.",
        "Area 1: R1 | ABR1 connects Area 1 and Area 0 | ABR2 connects Area 0 and Area 2 | Area 2: R4",
        "Chapter 7")
    code_block(doc, "! ── ABR1 Configuration ──────────────────────────────────\nhostname ABR1\nrouter ospf 1\n router-id 2.2.2.2\n network 192.168.1.0 0.0.0.255 area 1   ! Area 1 interface\n network 10.0.0.0 0.0.0.3 area 0        ! Area 0 backbone\n area 1 range 192.168.0.0 255.255.0.0   ! Summarize Area 1 routes\n\n! ── ABR2 Configuration ──────────────────────────────────────\nhostname ABR2\nrouter ospf 1\n router-id 3.3.3.3\n network 10.0.0.4 0.0.0.3 area 0        ! Area 0 backbone\n network 172.16.0.0 0.0.255.255 area 2   ! Area 2\n area 2 range 172.16.0.0 255.255.0.0\n\n! Verification\n! ABR1# show ip ospf     → shows ABR role, area counts\n! ABR1# show ip ospf database summary   → Type 3 LSAs from other areas\n! R1# show ip route   → O IA entries for inter-area routes")

    # Lab 8
    lab_header(doc, 8, "EIGRP Lab",
        "Configure EIGRP AS 100 on a 4-router topology and verify neighbor table, topology table, and routing table.",
        "R1 -- R2 -- R3 -- R4 in a chain; R1 and R4 also connected (dual path)",
        "Chapter 7")
    code_block(doc, "! ── All routers – EIGRP AS 100 ─────────────────────────\nR1(config)# router eigrp 100\nR1(config-router)# eigrp router-id 1.1.1.1\nR1(config-router)# network 10.0.0.0 0.0.0.3      ! R1-R2 link\nR1(config-router)# network 192.168.1.0 0.0.0.255  ! R1 LAN\nR1(config-router)# network 10.0.3.0 0.0.0.3      ! R1-R4 link\nR1(config-router)# no auto-summary\nR1(config-router)# passive-interface GigabitEthernet0/0\n\n! Verification commands\n! R1# show ip eigrp neighbors       → Adjacency table with hold time\n! R1# show ip eigrp topology         → All EIGRP topology entries\n! R1# show ip eigrp topology all-links  → Non-feasible entries too\n! R1# show ip route eigrp            → EIGRP routes with D prefix\n! R1# show ip eigrp interfaces       → Per-interface EIGRP stats")

    # Lab 9
    lab_header(doc, 9, "NAT/PAT Lab",
        "Configure NAT overload (PAT) on a border router; verify and troubleshoot NAT translations.",
        "PC1(192.168.1.10), PC2(192.168.1.11) behind R1 G0/0; R1 G0/1 connected to ISP with 203.0.113.5",
        "Chapter 4")
    code_block(doc, "! ── NAT Overload Lab ─────────────────────────────────────\naccess-list 1 permit 192.168.1.0 0.0.0.255\nip nat inside source list 1 interface GigabitEthernet0/1 overload\n\ninterface GigabitEthernet0/0\n ip nat inside\ninterface GigabitEthernet0/1\n ip nat outside\n\n! Verification\n! R1# show ip nat translations\n!  Pro  Inside global      Inside local        Outside local    Outside global\n!  tcp  203.0.113.5:1025   192.168.1.10:1025   8.8.8.8:443     8.8.8.8:443\n!  tcp  203.0.113.5:1026   192.168.1.11:1025   8.8.8.8:80      8.8.8.8:80\n! R1# show ip nat statistics\n! R1# clear ip nat translation *    ! Clear all translations")

    # Lab 10
    lab_header(doc, 10, "IPv6 Network Lab",
        "Configure IPv6 addressing and OSPFv3 on a 3-router topology.",
        "R1(2001:DB8:1::1/64) -- R2(2001:DB8:12::1/64) -- R3(2001:DB8:3::1/64)",
        "Chapter 3, 7")
    code_block(doc, "! ── IPv6 with OSPFv3 ─────────────────────────────────────\nipv6 unicast-routing\n\nR1(config)# interface GigabitEthernet0/1\nR1(config-if)# ipv6 address 2001:DB8:12::1/64\nR1(config-if)# ipv6 ospf 1 area 0\n\nR2(config)# ipv6 router ospf 1\nR2(config-rtr)# router-id 2.2.2.2\nR2(config)# interface GigabitEthernet0/0\nR2(config-if)# ipv6 address 2001:DB8:12::2/64\nR2(config-if)# ipv6 ospf 1 area 0\nR2(config)# interface GigabitEthernet0/1\nR2(config-if)# ipv6 address 2001:DB8:23::1/64\nR2(config-if)# ipv6 ospf 1 area 0\n\n! Verification\n! show ipv6 ospf neighbor\n! show ipv6 route ospf\n! ping ipv6 2001:DB8:3::1 source 2001:DB8:1::1")

    # Lab 11
    lab_header(doc, 11, "Wireless Security Lab",
        "Configure WPA2-Enterprise on a Cisco access point with RADIUS authentication.",
        "WLC -- AP -- Wireless Laptop; RADIUS Server at 192.168.100.200; Corporate LAN segment",
        "Chapter 8")
    code_block(doc, "! ── Wireless Security – WPA2-Enterprise (conceptual) ────\n! In Packet Tracer: Configure AP with WPA2 PSK (Enterprise not fully supported)\n! In GNS3 / production:\n!   1. Configure RADIUS server: shared secret, user database\n!   2. On WLC: Security → AAA → RADIUS servers\n!   3. Create WLAN: WPA2, 802.1X, select RADIUS server\n!   4. Client supplicant: EAP-PEAP with username/password\n\n! For Packet Tracer WPA2-Personal:\n! AP: Config → Port1 → SSID: CorpWiFi | WPA2-PSK | Password: MySecure@2026\n! Laptop: PC Wireless → Connect → CorpWiFi → Enter PSK\n\n! Verify:\n! Laptop can ping AP management IP\n! Laptop gets DHCP from corporate pool\n! Verify no un-encrypted traffic (in real environment: use Wireshark)")

    # Lab 12
    lab_header(doc, 12, "Network Monitoring Lab",
        "Configure SNMP v2c, Syslog to external server, and IP SLA ICMP monitoring.",
        "Router R1 with Internet access; Syslog/SNMP server at 192.168.1.200; all in same management network",
        "Chapter 10")
    code_block(doc, "! ── SNMP v2c ─────────────────────────────────────────────\nsnmp-server community MONITOR RO\nsnmp-server host 192.168.1.200 traps version 2c MONITOR\nsnmp-server enable traps\nsnmp-server location 'Main Data Center'\nsnmp-server contact noc@company.com\n\n! ── Syslog ────────────────────────────────────────────────────\nlogging 192.168.1.200\nlogging trap informational\nlogging source-interface Loopback0\nservice timestamps log datetime msec show-timezone\n\n! ── IP SLA ────────────────────────────────────────────────────\nip sla 1\n icmp-echo 8.8.8.8 source-interface GigabitEthernet0/1\n frequency 60\n timeout 5000\nip sla schedule 1 start-time now life forever\n\nip sla 2\n icmp-echo 1.1.1.1 source-interface GigabitEthernet0/1\n frequency 60\nip sla schedule 2 start-time now life forever\n\n! Verification\n! show snmp\n! show logging\n! show ip sla statistics")

    # Lab 13
    lab_header(doc, 13, "GRE Tunnel Lab with OSPF",
        "Configure a GRE tunnel between two routers and run OSPF over the tunnel to exchange routes.",
        "R1(WAN: 203.0.113.1/30) -- Internet -- R2(WAN: 198.51.100.1/30); LAN R1: 10.1.0.0/24; LAN R2: 10.2.0.0/24",
        "Chapters 6, 7, 8")
    code_block(doc, "! ── R1 GRE + OSPF ────────────────────────────────────────\ninterface Tunnel0\n ip address 172.16.100.1 255.255.255.252\n tunnel source GigabitEthernet0/1\n tunnel destination 198.51.100.1\n ip ospf network point-to-point   ! Disable DR/BDR on tunnel\n no shutdown\n\nrouter ospf 1\n router-id 1.1.1.1\n network 10.1.0.0 0.0.0.255 area 0\n network 172.16.100.0 0.0.0.3 area 0\n passive-interface GigabitEthernet0/0\n\n! ── R2 GRE + OSPF ────────────────────────────────────────────\ninterface Tunnel0\n ip address 172.16.100.2 255.255.255.252\n tunnel source GigabitEthernet0/1\n tunnel destination 203.0.113.1\n ip ospf network point-to-point\n no shutdown\n\nrouter ospf 1\n router-id 2.2.2.2\n network 10.2.0.0 0.0.0.255 area 0\n network 172.16.100.0 0.0.0.3 area 0\n\n! Verify: R1# show ip ospf neighbor → FULL state on Tunnel0\n! R1# show ip route → O 10.2.0.0/24 via 172.16.100.2 Tunnel0\n! R1# ping 10.2.0.1 source 10.1.0.1")

    # Lab 14
    lab_header(doc, 14, "Network Troubleshooting Scenarios",
        "Diagnose and fix 5 pre-broken network scenarios that simulate real-world failure conditions.",
        "Various topologies matching labs 1-13",
        "All previous chapters")
    body(doc, "Scenario 1 – Broken OSPF Adjacency:")
    bullet(doc, "Symptom: R1 and R2 cannot form OSPF neighbor relationship. show ip ospf neighbor shows INIT state.")
    bullet(doc, "Diagnosis: R1 has hello-interval 10; R2 has hello-interval 5. Timers must match.")
    bullet(doc, "Fix: R2(config-if)# ip ospf hello-interval 10 | ip ospf dead-interval 40")
    body(doc, "Scenario 2 – Wrong VLAN Assignment:")
    bullet(doc, "Symptom: PC in HR department cannot communicate with HR server on VLAN 10.")
    bullet(doc, "Diagnosis: SW1# show interfaces Fa0/1 switchport → Port is in VLAN 20 instead of VLAN 10.")
    bullet(doc, "Fix: SW1(config)# interface Fa0/1; switchport access vlan 10")
    body(doc, "Scenario 3 – Native VLAN Mismatch on Trunk:")
    bullet(doc, "Symptom: Some VLAN 1 traffic not being received across trunk. CDP warning about native VLAN mismatch.")
    bullet(doc, "Diagnosis: SW1 trunk native VLAN = 1; SW2 trunk native VLAN = 99.")
    bullet(doc, "Fix: Make both switches use the same native VLAN: switchport trunk native vlan 99 on both")
    body(doc, "Scenario 4 – ACL Blocking Legitimate Traffic:")
    bullet(doc, "Symptom: Users can ping server but HTTP requests time out.")
    bullet(doc, "Diagnosis: show access-lists → ACL 100 is denying TCP port 80 before the permit statement.")
    bullet(doc, "Fix: Reorder ACL using sequence numbers; ensure permit http comes before deny rules")
    body(doc, "Scenario 5 – NAT Misconfiguration:")
    bullet(doc, "Symptom: Internal hosts cannot reach Internet. show ip nat translations shows no entries.")
    bullet(doc, "Diagnosis: ip nat inside not configured on LAN interface; ACL references wrong subnet.")
    bullet(doc, "Fix: Apply ip nat inside to G0/0; verify ACL matches the correct source addresses")

    # Lab 15
    lab_header(doc, 15, "Complete Enterprise Network Capstone",
        "Build a full enterprise network integrating routing, switching, VLANs, OSPF, security, wireless, and NAT.",
        "Internet -- Edge Router (NAT/PAT) -- Core L3 Switch (OSPF) -- Dist SW1 + Dist SW2 -- 4x Access Switches -- End Hosts; Wireless APs on access switches; OSPF multi-area",
        "All chapters")
    code_block(doc, "! ── Capstone Summary – Key Configuration Elements ────────\n\n! 1. Edge Router: NAT overload, default route, OSPF redistribute default\n! 2. Core L3 Switch: ip routing, SVIs for VLANs 10-40, OSPF area 0\n! 3. Distribution Switches: EtherChannel LACP uplinks to core\n! 4. Access Switches: VLANs 10-40, port security, DHCP snooping, DAI\n! 5. OSPF: Multi-area (area 0 core, area 1 distribution-A, area 2 distribution-B)\n! 6. Security: Extended ACLs on edge, port security on access ports\n! 7. Wireless: WPA2 on APs, RADIUS server for enterprise auth\n! 8. Monitoring: SNMP v3, Syslog, IP SLA probes\n\n! ── Final Verification Checklist ─────────────────────────────\n! [ ] ping across all VLANs (inter-VLAN routing works)\n! [ ] PC in VLAN 10 can reach Internet (NAT working)\n! [ ] show ip ospf neighbor → all FULL adjacencies\n! [ ] show etherchannel summary → all SU\n! [ ] show ip dhcp binding → all expected hosts have leases\n! [ ] show ip nat translations → active entries during traffic\n! [ ] show ip access-lists → hit counts on security rules\n! [ ] Laptop connects wirelessly and gets DHCP\n! [ ] show snmp → SNMP configured; traps enabled")
    callout(doc, 'tip', 'Capstone Real-World Advice', "In real enterprise networks, document everything: use a network management system (NMS) for automated discovery, back up all configurations daily, and implement change management before making any configuration changes. Use ITIL or similar frameworks for structured change processes.")
    pb(doc)


# ── Chapter 12: Exam Preparation & Practice ──────────────────

def chapter12(doc):
    add_h1(doc, "Exam Preparation & Practice")
    body(doc, "This chapter consolidates your exam preparation with a side-by-side comparison of the Network+ and CCNA exam objectives, 100 practice questions with detailed explanations, a comprehensive CLI command reference cheat sheet, and structured study schedules for different learning paces.")

    add_h2(doc, "Network+ N10-009 vs CCNA 200-301 Comparison")
    make_table(doc,
        ["Domain", "Network+ N10-009", "CCNA 200-301", "Coverage in This Tutorial"],
        [
            ["1.0 Networking Concepts", "23% (Network fundamentals, OSI, ports/protocols)", "20% (Network access)", "Chapters 1-4"],
            ["2.0 Network Implementation", "19% (Switching, wireless, routing basics)", "20% (IP connectivity)", "Chapters 5-7"],
            ["3.0 Network Operations", "17% (Stats, performance, network docs)", "15% (IP services – DHCP, DNS, NAT)", "Chapters 4, 10"],
            ["4.0 Network Security", "19% (AAA, threats, firewalls, ACLs)", "15% (Security fundamentals)", "Chapter 9"],
            ["5.0 Network Troubleshooting", "22% (Methodologies, tools, scenarios)", "10% (Automation/programmability)", "Chapters 6, 11"],
            ["Automation & Programmability", "N/A (minimal)", "10%", "Chapter 10"],
            ["Exam Format", "90 questions, 90 minutes, performance-based Q", "120 minutes, ~100 questions, simlets/sims", "Chapter 12"],
            ["Passing Score", "720/900", "825/1000", "Practice until consistent 85%+"],
            ["Prerequisites", "9-12 months IT experience recommended", "None formal; CCNA fundamentals training recommended", "This tutorial covers both"],
            ["Validity", "3 years", "3 years", "Continue learning for recert"],
        ]
    )

    add_h2(doc, "100 Practice Questions")
    body(doc, "Work through all questions independently before checking answers. Questions marked [NET+] are specific to Network+ and [CCNA] are specific to CCNA. Questions without a tag appear on both exams.")

    qs = [
        ("Q1 [NET+/CCNA]", "Which OSI layer is responsible for end-to-end error detection and flow control?",
         "A) Layer 2 (Data Link)  B) Layer 3 (Network)  C) Layer 4 (Transport)  D) Layer 5 (Session)",
         "C – Layer 4 (Transport). TCP at the Transport layer provides connection-oriented reliable delivery with sequencing, error detection, and flow control (windowing)."),
        ("Q2 [NET+/CCNA]", "What is the default administrative distance of OSPF?",
         "A) 90  B) 100  C) 110  D) 120",
         "C – 110. OSPF has an AD of 110. EIGRP internal = 90; RIP = 120; IGRP = 100."),
        ("Q3 [CCNA]", "A router receives a packet destined for 192.168.5.25. The routing table contains: 192.168.5.0/24 via 10.0.0.1 (OSPF), 192.168.5.0/25 via 10.0.0.2 (static). Which route is used?",
         "A) OSPF route via 10.0.0.1  B) Static route via 10.0.0.2  C) Both (load balance)  D) Neither (dropped)",
         "B – Static route via 10.0.0.2. Longest prefix match (/25 is more specific than /24) takes priority regardless of AD."),
        ("Q4 [NET+/CCNA]", "Which command saves the running configuration to NVRAM on a Cisco device?",
         "A) copy startup-config running-config  B) copy running-config startup-config  C) write erase  D) reload",
         "B – copy running-config startup-config. This copies the active config to NVRAM so it persists after reload. 'wr' is the abbreviated equivalent."),
        ("Q5 [CCNA]", "OSPF hello packets are sent to which multicast address on multi-access networks?",
         "A) 224.0.0.5  B) 224.0.0.6  C) 224.0.0.9  D) 224.0.0.10",
         "A – 224.0.0.5 (all OSPF routers). 224.0.0.6 is for DR/BDR only. 224.0.0.9 = RIPv2. 224.0.0.10 = EIGRP."),
        ("Q6 [NET+/CCNA]", "Which IPv6 address type is equivalent to IPv4 private addressing (RFC 1918)?",
         "A) Global Unicast  B) Link-Local  C) Unique Local  D) Anycast",
         "C – Unique Local (FC00::/7, commonly FD00::/8). Not routable on the Internet; used within organizations."),
        ("Q7 [NET+/CCNA]", "What is the broadcast address for the subnet 172.16.64.0/18?",
         "A) 172.16.64.255  B) 172.16.127.255  C) 172.16.95.255  D) 172.16.255.255",
         "B – 172.16.127.255. /18 = 255.255.192.0. Block size = 256-192 = 64. Subnets: 0, 64, 128... 172.16.64.0 → broadcast = 172.16.127.255."),
        ("Q8 [CCNA]", "Which STP port state forwards frames and learns MAC addresses?",
         "A) Blocking  B) Listening  C) Learning  D) Forwarding",
         "D – Forwarding. Learning state learns MACs but does NOT forward user frames. Listening does neither (only STP BPDUs). Blocking drops all user frames."),
        ("Q9 [CCNA]", "What is the purpose of the 'ip helper-address' command?",
         "A) Assign IP to interface  B) Forward DHCP broadcasts to a unicast server  C) Configure NAT  D) Enable OSPF neighbor discovery",
         "B – Forwards DHCP broadcasts across router boundaries as unicast packets to the specified DHCP server."),
        ("Q10 [NET+]", "Which cable type supports 10 Gbps at distances up to 100 meters?",
         "A) Cat5e  B) Cat6  C) Cat6a  D) Cat7",
         "C – Cat6a (Category 6 Augmented) supports 10GBASE-T at full 100m distance. Cat6 supports 10G only up to 55m."),
        ("Q11 [CCNA]", "In EIGRP, which condition must be met for a route to qualify as a feasible successor?",
         "A) Its AD must be less than the successor's FD  B) Its FD must equal the successor's FD  C) Its metric must be lower than any other route  D) It must be directly connected",
         "A – A neighbor's Reported Distance (RD/AD) must be less than the local Feasible Distance (FD) of the current successor. This is the Feasibility Condition, guaranteeing a loop-free backup path."),
        ("Q12 [NET+/CCNA]", "Which protocol uses UDP port 69?",
         "A) TFTP  B) SNMP  C) Syslog  D) NTP",
         "A – TFTP (Trivial File Transfer Protocol) uses UDP 69. SNMP = UDP 161/162; Syslog = UDP 514; NTP = UDP 123."),
        ("Q13 [CCNA]", "A switch port is in err-disabled state. What is the most likely cause?",
         "A) Speed mismatch  B) Port security violation in shutdown mode  C) VLAN mismatch  D) STP loop detected",
         "B – Port security in shutdown mode (the default) err-disables the port when a MAC violation occurs. Also, BPDU Guard triggers err-disabled when a BPDU is received on a PortFast-enabled port."),
        ("Q14 [NET+/CCNA]", "Which layer of the OSI model do routers operate at?",
         "A) Layer 1  B) Layer 2  C) Layer 3  D) Layer 4",
         "C – Layer 3 (Network). Routers make forwarding decisions based on IP addresses (logical addresses). Switches operate at Layer 2."),
        ("Q15 [CCNA]", "What does the acronym DORA stand for in DHCP?",
         "A) Detect, Offer, Request, Acknowledge  B) Discover, Offer, Request, Acknowledge  C) Discover, Order, Relay, Assign  D) Define, Offer, Request, Assign",
         "B – DORA: Discover (client broadcasts), Offer (server proposes IP), Request (client formally requests), Acknowledge (server confirms assignment)."),
        ("Q16 [CCNA]", "Which routing protocol uses the DUAL algorithm for loop-free path calculation?",
         "A) OSPF  B) RIPv2  C) EIGRP  D) IS-IS",
         "C – EIGRP uses the Diffusing Update Algorithm (DUAL) developed by J.J. Garcia-Luna-Aceves. It guarantees loop-free paths and enables rapid failover to feasible successors without reconvergence."),
        ("Q17 [NET+/CCNA]", "Which of the following are private IPv4 address ranges? (Select 2)",
         "A) 10.0.0.0/8  B) 172.16.0.0/12  C) 192.0.2.0/24  D) 203.0.113.0/24",
         "A and B – 10.0.0.0/8 and 172.16.0.0/12 (through 172.31.255.255) are RFC 1918 private ranges. 192.0.2.0/24 and 203.0.113.0/24 are documentation address ranges (not private, not Internet-routable)."),
        ("Q18 [CCNA]", "What is the native VLAN used for on an 802.1Q trunk?",
         "A) Management traffic only  B) Frames sent without a VLAN tag  C) Voice traffic  D) Routed traffic",
         "B – The native VLAN is the one VLAN on a trunk that is transmitted without an 802.1Q VLAN tag. Mismatched native VLANs cause traffic to be placed in the wrong VLAN."),
        ("Q19 [CCNA]", "Which OSPF LSA type is originated by an ABR and describes routes in other areas?",
         "A) Type 1  B) Type 2  C) Type 3  D) Type 5",
         "C – Type 3 (Summary LSA) is originated by ABRs and describes networks in one area to routers in other areas. Type 1 = router LSA; Type 2 = network LSA (DR); Type 5 = external (ASBR)."),
        ("Q20 [NET+/CCNA]", "Which command displays the current active configuration on a Cisco device?",
         "A) show startup-config  B) show running-config  C) show flash  D) show version",
         "B – 'show running-config' displays the current configuration held in RAM. 'show startup-config' shows the saved configuration in NVRAM."),
    ]
    more_qs = [
        ("Q21 [NET+]", "A user reports they cannot access the Internet. Their IP is 169.254.88.100. What is the likely cause?",
         "A) DNS server failure  B) DHCP server unreachable (APIPA address assigned)  C) Default gateway wrong  D) Firewall blocking HTTP",
         "B – 169.254.x.x is an APIPA (Automatic Private IP Addressing) address, automatically assigned when a DHCP server cannot be reached. The client has no valid IP configuration."),
        ("Q22 [CCNA]", "What LACP mode causes a port to actively initiate EtherChannel negotiation?",
         "A) auto  B) desirable  C) active  D) on",
         "C – LACP 'active' mode initiates negotiation. 'passive' responds but does not initiate. 'desirable' and 'auto' are PAgP modes (Cisco proprietary). 'on' forces EtherChannel without LACP."),
        ("Q23 [NET+/CCNA]", "Which protocol resolves IP addresses to MAC addresses on a local network?",
         "A) RARP  B) ARP  C) NDP  D) DNS",
         "B – ARP (Address Resolution Protocol) resolves IPv4 addresses to MAC addresses. IPv6 uses NDP (Neighbor Discovery Protocol) instead of ARP. RARP is obsolete (reverse ARP: MAC to IP)."),
        ("Q24 [CCNA]", "Which OSPF network type does NOT elect a DR/BDR?",
         "A) Broadcast  B) Point-to-multipoint  C) NBMA  D) Point-to-point",
         "D – Point-to-point networks do not elect a DR/BDR because there are only two routers. Broadcast and NBMA networks elect DR/BDR. Point-to-multipoint does not elect DR/BDR but uses different flooding behavior."),
        ("Q25 [NET+/CCNA]", "What is the maximum number of usable hosts on a /29 subnet?",
         "A) 4  B) 6  C) 8  D) 14",
         "B – /29 has 3 host bits: 2^3 - 2 = 6 usable hosts. The 8 addresses include network and broadcast."),
        ("Q26 [CCNA]", "Which command enables SSH version 2 on a Cisco router?",
         "A) ip ssh v2  B) ip ssh version 2  C) transport input ssh 2  D) crypto key version 2",
         "B – 'ip ssh version 2' enables SSHv2. You must also configure 'ip domain-name' and 'crypto key generate rsa' before SSH can function."),
        ("Q27 [NET+]", "Which wireless frequency band provides the MOST non-overlapping channels?",
         "A) 2.4 GHz (3 channels)  B) 5 GHz (24+ channels)  C) 6 GHz (many channels)  D) Both B and C",
         "D – Both 5 GHz and 6 GHz provide many more non-overlapping channels than 2.4 GHz. 2.4 GHz has only 3 non-overlapping channels (1, 6, 11). 6 GHz (Wi-Fi 6E) adds the most new spectrum."),
        ("Q28 [CCNA]", "What is the purpose of 'no auto-summary' in an EIGRP configuration?",
         "A) Disable OSPF  B) Prevent automatic summarization at classful boundaries  C) Disable VLSM  D) Remove static routes",
         "B – By default, older EIGRP automatically summarizes routes at classful boundaries (classful behavior). 'no auto-summary' enables classless behavior, essential for VLSM and discontiguous networks."),
        ("Q29 [NET+/CCNA]", "A switch receives a frame with a destination MAC address of FF:FF:FF:FF:FF:FF. What action does it take?",
         "A) Drop it  B) Forward to the port where that MAC was learned  C) Flood out all ports except the incoming port  D) Forward to the default gateway",
         "C – Broadcast frames (FF:FF:FF:FF:FF:FF) are flooded out all ports except the receiving port. Switches cannot learn broadcast addresses."),
        ("Q30 [CCNA]", "Which SNMPv3 security level provides both authentication AND privacy (encryption)?",
         "A) noAuthNoPriv  B) authNoPriv  C) authPriv  D) privAuth",
         "C – authPriv provides authentication (MD5/SHA) AND privacy (DES/AES encryption). authNoPriv provides authentication but no encryption. noAuthNoPriv is equivalent to SNMPv1/v2c community strings."),
    ]
    rest_qs = [
        ("Q31 [CCNA]", "Which command enables OSPF on all interfaces in the 10.0.0.0/8 range on router R1?",
         "A) network 10.0.0.0 0.255.255.255 area 0  B) network 10.0.0.0 255.0.0.0 area 0  C) ospf network 10.0.0.0/8  D) ip ospf 1 area 0",
         "A – OSPF uses wildcard masks (inverse of subnet mask) with the 'network' statement. 0.255.255.255 is the wildcard for /8. Option B uses the actual subnet mask which is incorrect syntax."),
        ("Q32 [NET+/CCNA]", "A packet arrives at a router with a TTL of 1. What happens?",
         "A) The packet is forwarded normally  B) The packet is dropped and an ICMP Time Exceeded message is sent back  C) The TTL is incremented and forwarded  D) The packet is held for 1 second",
         "B – When a router receives a packet with TTL=1, it decrements TTL to 0 and drops the packet, sending an ICMP Type 11 (Time Exceeded) message to the source. This is how traceroute works."),
        ("Q33 [CCNA]", "You configure 'spanning-tree portfast' on a switch port. What is the effect?",
         "A) The port skips Listening and Learning states, going directly to Forwarding  B) The port is permanently in Forwarding state  C) The port will never receive BPDUs  D) STP is disabled globally",
         "A – PortFast causes a port to bypass Listening (15s) and Learning (15s) states, transitioning immediately to Forwarding. It is intended only for access ports connected to end devices, not to other switches."),
        ("Q34 [NET+/CCNA]", "Which DNS record type is used to map an IPv6 address to a hostname?",
         "A) A  B) AAAA  C) PTR  D) CNAME",
         "B – AAAA records map a hostname to an IPv6 address (128-bit). A records map to IPv4 addresses (32-bit). PTR records are for reverse DNS lookup. CNAME creates an alias."),
        ("Q35 [NET+]", "A network technician measures the signal-to-noise ratio on a Wi-Fi network and finds it is very low. What is the likely impact?",
         "A) Faster data rates  B) Higher retransmission rates and degraded throughput  C) Better security  D) Wider coverage area",
         "B – A low SNR means the noise floor is close to or above the signal level, causing high error rates and retransmissions. This degrades throughput and reliability. A high SNR is desirable."),
        ("Q36 [CCNA]", "Which statement about VTP (VLAN Trunking Protocol) is correct?",
         "A) VTP is required for VLANs to function  B) A VTP transparent switch forwards VTP advertisements but does not apply them  C) VTP client mode allows creating new VLANs  D) VTP version 1 supports extended-range VLANs (1006-4094)",
         "B – A VTP transparent switch passes VTP advertisements to other switches but does not update its own VLAN database from them. VTP is NOT required. Client mode cannot create VLANs. Extended VLANs require VTP v3."),
        ("Q37 [NET+/CCNA]", "Which of the following correctly describes the function of a proxy server?",
         "A) It assigns IP addresses to clients  B) It acts on behalf of clients, caching content and filtering requests  C) It translates private IPs to public IPs  D) It provides wireless access",
         "B – A proxy server intercepts client requests, can cache responses for efficiency, filter content (URL filtering), and provide anonymity. NAT translates addresses; DHCP assigns addresses."),
        ("Q38 [CCNA]", "What is the purpose of the OSPF 'router-id' command?",
         "A) Assign the router's IP address  B) Set a unique 32-bit identifier for this OSPF router in the domain  C) Set the OSPF process number  D) Configure the default route",
         "B – The router-id is a unique 32-bit value that identifies the router in OSPF. It is used in LSAs and DR/BDR elections. Without manual configuration, OSPF picks the highest loopback IP or highest active interface IP."),
        ("Q39 [NET+]", "Which port number does HTTPS use?",
         "A) 80  B) 443  C) 8080  D) 8443",
         "B – HTTPS uses TCP port 443. HTTP uses TCP 80. Port 8080 is a common alternate HTTP port. 8443 is sometimes used for alternate HTTPS."),
        ("Q40 [CCNA]", "A router has two equal-cost paths to a destination network. By default, what does Cisco IOS do?",
         "A) Use only the first path  B) Use load balancing across both paths (CEF per-flow or per-packet)  C) Drop traffic  D) Use the path with the lowest AD",
         "B – Cisco IOS supports equal-cost load balancing (ECMP). By default, CEF performs per-flow (src-dst) load balancing across equal-cost paths. Maximum paths default is 4; configurable up to 32 for OSPF/EIGRP."),
        ("Q41 [NET+/CCNA]", "Which protocol is used to securely transfer files and provides both authentication and encryption?",
         "A) FTP  B) TFTP  C) SFTP  D) HTTP",
         "C – SFTP (SSH File Transfer Protocol) runs over SSH and provides encrypted, authenticated file transfers. FTP sends credentials in cleartext. TFTP has no authentication. HTTP is for web, not file transfer."),
        ("Q42 [CCNA]", "What does the 'ip dhcp excluded-address' command do?",
         "A) Removes DHCP from the interface  B) Prevents those addresses from being handed out by the DHCP pool  C) Blocks DHCP on specific ports  D) Excludes hosts from VLAN assignment",
         "B – 'ip dhcp excluded-address first last' reserves a range of addresses that the DHCP server will not assign. Used to set aside addresses for routers, servers, printers with static IPs."),
        ("Q43 [NET+]", "Which of the following is a characteristic of UDP compared to TCP?",
         "A) Connection-oriented  B) Guaranteed delivery  C) Lower overhead and faster transmission  D) Flow control with windowing",
         "C – UDP is connectionless and has lower overhead (8-byte header vs. 20+ bytes TCP), making it faster for applications that can tolerate some loss, such as streaming video, VoIP, DNS queries."),
        ("Q44 [CCNA]", "You see 'S* 0.0.0.0/0 [1/0] via 203.0.113.1' in the routing table. What does this mean?",
         "A) This is an OSPF default route  B) This is a static default route pointing to 203.0.113.1  C) This route has failed  D) This is an EIGRP summary route",
         "B – 'S*' means a static route that is also the candidate default route (gateway of last resort). [1/0] = AD 1, metric 0. All traffic with no more specific match is forwarded to 203.0.113.1."),
        ("Q45 [NET+/CCNA]", "What type of attack involves sending frames with a spoofed source MAC to overflow the switch MAC table, causing the switch to flood all frames?",
         "A) ARP poisoning  B) MAC flooding attack  C) VLAN hopping  D) DHCP starvation",
         "B – A MAC flooding attack (using tools like macof) fills the CAM table with fake MAC entries, causing the switch to act like a hub and flood all traffic, allowing the attacker to sniff frames."),
        ("Q46 [CCNA]", "Which EtherChannel protocol is IEEE standard (not Cisco proprietary)?",
         "A) PAgP  B) LACP  C) RSTP  D) VTP",
         "B – LACP (Link Aggregation Control Protocol) is the IEEE 802.3ad standard. PAgP (Port Aggregation Protocol) is Cisco proprietary. Both negotiate EtherChannel bundles."),
        ("Q47 [NET+]", "A company wants to allow only specific devices to connect to their Wi-Fi network. Which feature would they use?",
         "A) SSID hiding  B) MAC address filtering  C) WPA3 SAE  D) DHCP reservation",
         "B – MAC address filtering allows only devices with pre-approved MAC addresses to associate with the AP. Note: this is not strong security since MACs can be spoofed, but it is a basic access control."),
        ("Q48 [CCNA]", "What is the purpose of BPDU Guard?",
         "A) Blocks all BPDUs on trunk ports  B) Err-disables a PortFast-enabled port if a BPDU is received, preventing loops  C) Prevents root bridge election  D) Enables rapid port transition",
         "B – BPDU Guard protects PortFast-enabled access ports. If a BPDU is received (indicating someone plugged in a switch), the port is immediately err-disabled, preventing a rogue switch from disrupting STP."),
        ("Q49 [NET+/CCNA]", "Which IPv6 address begins with FE80::/10?",
         "A) Global unicast  B) Unique local  C) Link-local  D) Multicast",
         "C – Link-local addresses begin with FE80::/10 (FE80 to FEBF). They are automatically configured on every IPv6 interface and are only valid on the local link. They cannot be routed off the segment."),
        ("Q50 [CCNA]", "You need to permit only web traffic (HTTP) from 192.168.10.0/24 to any destination. Which ACL entry is correct?",
         "A) access-list 110 permit tcp 192.168.10.0 0.0.0.255 any eq 80  B) access-list 10 permit 192.168.10.0 0.0.0.255  C) access-list 110 permit ip any 192.168.10.0  D) access-list 10 permit tcp any eq 80",
         "A – Extended ACL 110, permitting TCP from source 192.168.10.0/24 (wildcard 0.0.0.255) to any destination, destination port 80 (HTTP). Extended ACLs can specify protocol, source, destination, and port."),
        ("Q51 [NET+]", "Which of the following best describes a honeypot?",
         "A) An encrypted VPN endpoint  B) A decoy system designed to attract and study attackers  C) A firewall rule blocking malicious IPs  D) A patch management server",
         "B – A honeypot is an intentionally vulnerable system placed in a network to lure attackers. Security teams monitor it to study attack techniques, gather intelligence, and detect intrusions."),
        ("Q52 [CCNA]", "When configuring a router-on-a-stick, what must be configured on the physical interface before creating subinterfaces?",
         "A) IP address  B) Encapsulation dot1q  C) 'no shutdown' to bring the physical interface up  D) VLAN database",
         "C – The physical interface must be brought up with 'no shutdown' first. Subinterfaces inherit the physical interface state. No IP address is configured on the physical interface itself; IPs go on subinterfaces."),
        ("Q53 [NET+/CCNA]", "What is the default lease time for a Cisco IOS DHCP pool?",
         "A) 12 hours  B) 24 hours  C) 48 hours  D) 1 day (86400 seconds)",
         "D – The Cisco IOS DHCP server default lease time is 1 day. It can be changed with the 'lease days hours minutes' command within the DHCP pool configuration."),
        ("Q54 [CCNA]", "Which OSPF state indicates two routers have successfully exchanged LSA headers?",
         "A) 2-Way  B) ExStart  C) Exchange  D) Loading",
         "C – In the Exchange state, routers send DBD (Database Description) packets listing their LSA headers. ExStart establishes master/slave. 2-Way is when Hello exchange is complete. Loading is when actual LSAs are requested/sent."),
        ("Q55 [NET+]", "A user on VLAN 20 cannot ping a user on VLAN 30 but can ping users on VLAN 20. What is the most likely cause?",
         "A) Duplicate IP addresses  B) No inter-VLAN routing configured  C) STP blocking the port  D) Incorrect duplex",
         "B – VLANs are separate broadcast domains. Communication between VLANs requires a Layer 3 device (router or Layer 3 switch) to perform inter-VLAN routing. Without it, VLAN 20 cannot reach VLAN 30."),
        ("Q56 [CCNA]", "What does 'passive-interface' do in OSPF configuration?",
         "A) Disables OSPF on the interface  B) Prevents OSPF Hello packets from being sent but still advertises the network  C) Removes the interface from the routing table  D) Sets the interface to passive mode for STP",
         "B – 'passive-interface' in OSPF stops the router from sending/receiving OSPF Hello packets on that interface (no neighbor formation), but the network connected to that interface is still advertised in LSAs. Used on LAN interfaces not connecting to other OSPF routers."),
        ("Q57 [NET+/CCNA]", "Which of the following is NOT a benefit of using VLANs?",
         "A) Reduced broadcast domains  B) Improved security by isolating traffic  C) Elimination of the need for routing between segments  D) Logical grouping of users regardless of physical location",
         "C – VLANs create separate broadcast domains and improve security and management, but routing is still needed to communicate between VLANs. VLANs do NOT eliminate the need for a router or Layer 3 switch."),
        ("Q58 [CCNA]", "Which command verifies that a GRE tunnel interface is up?",
         "A) show ip route  B) show interfaces tunnel 0  C) show tunnel gre  D) debug gre tunnel",
         "B – 'show interfaces tunnel 0' shows the tunnel interface status, encapsulation type, IP address, keepalive statistics, and packet counters. The tunnel line protocol is 'up' when the underlying routed path exists."),
        ("Q59 [NET+]", "Which of the following attack types attempts to exhaust all available DHCP addresses?",
         "A) ARP poisoning  B) DHCP starvation  C) MAC spoofing  D) Replay attack",
         "B – DHCP starvation floods the DHCP server with requests using spoofed MAC addresses, exhausting the IP address pool. Legitimate clients then cannot obtain addresses. DHCP snooping mitigates this."),
        ("Q60 [CCNA]", "You want to allow management traffic via SSH to a router only from the 192.168.1.0/24 network. Which ACL type should you use?",
         "A) Standard ACL applied outbound on vty lines  B) Extended ACL applied inbound on the interface  C) Standard ACL applied to vty lines with 'access-class'  D) Named ACL applied to management plane only",
         "C – Standard ACLs applied to vty lines using 'access-class ACL in' restrict which source IPs can initiate SSH/Telnet sessions to the router. Standard ACLs filter by source IP only, which is appropriate here."),
        ("Q61 [NET+/CCNA]", "Which wireless standard introduced MU-MIMO and operates on both 2.4 GHz and 5 GHz?",
         "A) 802.11g  B) 802.11n  C) 802.11ac  D) 802.11ax",
         "B – 802.11n (Wi-Fi 4) introduced MIMO (multiple antennas) and dual-band 2.4/5 GHz support. 802.11ac (Wi-Fi 5) introduced MU-MIMO but only on 5 GHz. 802.11ax (Wi-Fi 6) improved MU-MIMO on both bands."),
        ("Q62 [CCNA]", "What is the maximum number of equal-cost paths OSPF can use by default in Cisco IOS?",
         "A) 2  B) 4  C) 8  D) 16",
         "B – Cisco IOS OSPF defaults to 4 equal-cost paths for ECMP load balancing. This can be changed with 'maximum-paths N' under 'router ospf'. The maximum is typically 32."),
        ("Q63 [NET+]", "A company is implementing a solution to prevent employees from accessing social media sites. Which technology is most appropriate?",
         "A) IDS  B) Content filtering / web proxy  C) NAT  D) Port security",
         "B – A web proxy or content filter (URL filter) can block access to specific categories of websites (social media, gambling, etc.). IDS detects attacks. NAT translates addresses. Port security restricts MACs."),
        ("Q64 [CCNA]", "Which command would you use to verify the OSPF neighbor state on a Cisco router?",
         "A) show ip route ospf  B) show ip ospf  C) show ip ospf neighbor  D) show ospf adjacency",
         "C – 'show ip ospf neighbor' shows each OSPF neighbor's router ID, priority, state (Full, 2-Way, etc.), dead timer, neighbor's IP, and the interface. This is the primary verification command for OSPF adjacency."),
        ("Q65 [NET+/CCNA]", "In a full mesh topology with 6 nodes, how many connections are required?",
         "A) 6  B) 10  C) 15  D) 12",
         "C – Full mesh connections = n(n-1)/2 = 6×5/2 = 15. Each node connects directly to every other node. Full mesh provides maximum redundancy but is expensive and difficult to scale."),
        ("Q66 [CCNA]", "Which protocol does IPv6 use instead of ARP for address resolution?",
         "A) ICMPv6 NDP (Neighbor Discovery)  B) RARP  C) BOOTP  D) DHCPv6",
         "A – IPv6 uses ICMPv6 Neighbor Discovery Protocol (NDP) for address resolution, replacing ARP. NDP uses Neighbor Solicitation and Neighbor Advertisement messages (multicast) instead of ARP broadcasts."),
        ("Q67 [NET+]", "Which of the following accurately describes a stateful firewall?",
         "A) Filters packets only based on IP address and port  B) Tracks active connections and makes forwarding decisions based on connection state  C) Cannot filter return traffic  D) Operates at Layer 2",
         "B – A stateful firewall maintains a connection state table and can determine if a packet is part of an established session. Return traffic from allowed outbound connections is automatically permitted without an explicit rule."),
        ("Q68 [CCNA]", "What is the command to set a Cisco switch port to trunk mode unconditionally?",
         "A) switchport mode dynamic desirable  B) switchport mode trunk  C) switchport trunk encapsulation dot1q  D) switchport access vlan trunk",
         "B – 'switchport mode trunk' sets the port to permanent trunk mode. On some switches, you must first set encapsulation with 'switchport trunk encapsulation dot1q'. 'dynamic desirable' actively negotiates trunking."),
        ("Q69 [NET+/CCNA]", "Which of the following is a key difference between IDS and IPS?",
         "A) IDS blocks traffic inline; IPS only alerts  B) IPS is inline and can block traffic; IDS is passive and only monitors/alerts  C) IDS is used for wireless; IPS is for wired  D) IPS cannot detect threats",
         "B – IPS (Intrusion Prevention System) is deployed inline in the network path and can block malicious traffic in real-time. IDS (Intrusion Detection System) operates in promiscuous mode, analyzes traffic passively, and generates alerts."),
        ("Q70 [CCNA]", "Which EIGRP metric components are used in the composite metric by default? (Select 2)",
         "A) Bandwidth  B) Reliability  C) Delay  D) Load",
         "A and C – EIGRP's composite metric uses Bandwidth (of the slowest link in path) and Delay (cumulative delay) by default. Reliability and Load can be included but are disabled by default due to instability."),
        ("Q71 [NET+]", "Which type of DNS record is used for reverse DNS lookups (IP to hostname)?",
         "A) A  B) CNAME  C) PTR  D) NS",
         "C – PTR (Pointer) records are used for reverse DNS lookups, mapping an IP address back to a hostname. They reside in the in-addr.arpa zone for IPv4 and ip6.arpa for IPv6."),
        ("Q72 [CCNA]", "What happens when a DHCP-snooping-enabled switch receives a DHCP Offer from an untrusted port?",
         "A) The offer is forwarded normally  B) The offer is discarded  C) The port is err-disabled  D) An alert is sent to syslog only",
         "B – DHCP snooping drops DHCP server messages (Offer, ACK, NAK) received on untrusted ports. Only designated trusted uplink ports are allowed to receive server responses. This prevents rogue DHCP server attacks."),
        ("Q73 [NET+/CCNA]", "Which command on a Cisco device shows the hardware platform, IOS version, and system uptime?",
         "A) show running-config  B) show processes  C) show version  D) show ip interface brief",
         "C – 'show version' displays the IOS software version, platform/hardware info (DRAM, flash), system uptime, configuration register, and the last reload reason. Essential for inventory and troubleshooting."),
        ("Q74 [CCNA]", "You need to summarize the networks 172.16.0.0/24 through 172.16.3.0/24 into a single route. What is the summary address?",
         "A) 172.16.0.0/22  B) 172.16.0.0/23  C) 172.16.0.0/21  D) 172.16.0.0/24",
         "A – 172.16.0.0, 172.16.1.0, 172.16.2.0, 172.16.3.0 – these 4 networks differ in bits 23 and 22 (binary 00, 01, 10, 11). The common prefix is /22. Summary = 172.16.0.0/22."),
        ("Q75 [NET+]", "A user connects to a website and sees a certificate warning stating the certificate is issued by an unknown authority. What is the most likely issue?",
         "A) The website is down  B) The certificate is self-signed or issued by an untrusted CA  C) The user's browser is outdated  D) DNS is not working",
         "B – Certificate warnings appear when the server presents a certificate not signed by a trusted Certificate Authority (CA) in the browser's trust store, or the certificate is self-signed. This can indicate misconfiguration or a MITM attack."),
        ("Q76 [CCNA]", "Which command configures a Cisco router interface with the second usable host address of the 192.168.10.0/28 network?",
         "A) ip address 192.168.10.2 255.255.255.240  B) ip address 192.168.10.1 255.255.255.240  C) ip address 192.168.10.2 255.255.255.0  D) ip address 192.168.10.14 255.255.255.240",
         "A – /28 = 255.255.255.240, block size 16. Network = .0, broadcast = .15. First usable = .1, second usable = .2. 'ip address 192.168.10.2 255.255.255.240' is correct."),
        ("Q77 [NET+/CCNA]", "What does APIPA stand for, and what address range does it use?",
         "A) Automatic Private IP Addressing – 169.254.0.0/16  B) Automatic Protocol Internet Addressing – 192.168.0.0/16  C) Auto-Provisioned IP Addressing – 172.16.0.0/12  D) Assigned Private IP Addressing – 10.0.0.0/8",
         "A – APIPA (Automatic Private IP Addressing) assigns addresses in 169.254.0.0/16 (169.254.1.0 through 169.254.254.255) when a DHCP server cannot be reached. APIPA devices can communicate with other APIPA devices on the same subnet only."),
        ("Q78 [CCNA]", "Which OSPF LSA type describes the entire topology within an area and is generated by every OSPF router?",
         "A) Type 1 (Router LSA)  B) Type 2 (Network LSA)  C) Type 3 (Summary LSA)  D) Type 5 (External LSA)",
         "A – Type 1 Router LSA is generated by every router and describes its directly connected links within an area. It is flooded throughout the area. Together, all Type 1 and Type 2 LSAs build the LSDB for SPF calculation."),
        ("Q79 [NET+]", "Which protocol is used by network management systems to receive unsolicited alerts from managed devices?",
         "A) SNMP Get  B) SNMP Trap / Inform  C) Syslog  D) NetFlow",
         "B – SNMP Traps are unsolicited notifications sent by managed devices (agents) to the NMS when a significant event occurs. Inform messages are similar but require an acknowledgment. SNMP Get is a poll-based query."),
        ("Q80 [CCNA]", "What is the purpose of 'ip nat inside source list ACL interface GigabitEthernet0/0 overload'?",
         "A) Configure static NAT for one IP  B) Configure dynamic NAT without PAT  C) Configure PAT (NAT overload) using the outside interface IP  D) Restrict NAT to ACL-matched hosts only",
         "C – This command configures PAT (Port Address Translation, NAT overload). 'overload' enables PAT so many inside hosts can share the single outside interface IP address. The ACL specifies which source IPs are translated."),
        ("Q81 [NET+/CCNA]", "Which of the following is a Layer 2 protocol used for neighbor discovery that is vendor-neutral?",
         "A) CDP  B) LLDP  C) OSPF  D) ARP",
         "B – LLDP (Link Layer Discovery Protocol) is the IEEE 802.1AB open standard for neighbor discovery. CDP (Cisco Discovery Protocol) is Cisco proprietary. Both operate at Layer 2."),
        ("Q82 [CCNA]", "How does RSTP (802.1w) improve upon classic STP (802.1D)?",
         "A) Eliminates STP entirely  B) Uses per-VLAN instances  C) Achieves faster convergence (sub-second) through edge ports and handshake mechanisms  D) Requires fewer switches",
         "C – RSTP achieves faster convergence (typically under 1 second) by using edge ports (PortFast equivalent) and a proposal/agreement handshake for rapid port transitions, eliminating the 30–50 second delay of classic STP."),
        ("Q83 [NET+]", "Which of the following BEST describes a zero-day vulnerability?",
         "A) A vulnerability that has been patched by the vendor  B) A vulnerability that is unknown to the vendor and has no available patch  C) A vulnerability in new hardware  D) A vulnerability first discovered 24 hours after release",
         "B – A zero-day vulnerability is one that is unknown to the software vendor (or for which no patch exists), giving defenders zero days to prepare or respond before it can be exploited."),
        ("Q84 [CCNA]", "Which command shows all STP information for VLAN 10, including root bridge and port roles?",
         "A) show vlan 10  B) show spanning-tree vlan 10  C) show stp vlan 10  D) show mac address-table vlan 10",
         "B – 'show spanning-tree vlan 10' displays the root bridge ID, local bridge ID, port roles (root, designated, alternate), port states (forwarding, blocking), and STP timers for VLAN 10."),
        ("Q85 [NET+/CCNA]", "A company needs to ensure that only authorized DHCP servers can respond to clients. Which feature provides this?",
         "A) Dynamic ARP Inspection  B) Port security  C) DHCP snooping  D) 802.1X",
         "C – DHCP snooping distinguishes between trusted (uplink/server) and untrusted (client) ports. DHCP server replies received on untrusted ports are dropped, preventing rogue DHCP servers."),
        ("Q86 [CCNA]", "What is the administrative distance of a directly connected route?",
         "A) 0  B) 1  C) 5  D) 20",
         "A – Directly connected routes have an AD of 0, meaning they are the most trusted source of routing information. Static routes have AD 1. OSPF = 110; EIGRP internal = 90."),
        ("Q87 [NET+]", "Which of the following is an advantage of fiber optic cable over copper twisted pair?",
         "A) Less expensive  B) Immune to EMI and capable of much longer distances  C) Easier to terminate  D) Works with all existing copper equipment",
         "B – Fiber optic cable transmits light, making it immune to electromagnetic interference (EMI) and capable of longer distances (tens of kilometers for single-mode) at very high speeds. It is more expensive and harder to terminate than copper."),
        ("Q88 [CCNA]", "Which OSPF timer must match on two routers for them to become neighbors?",
         "A) SPF timer  B) Dead interval and Hello interval  C) Retransmit interval  D) LSA refresh timer",
         "B – OSPF neighbors must have matching Hello intervals (default 10s on point-to-point/broadcast) and Dead intervals (default 4× hello). They must also be in the same area and have compatible authentication settings."),
        ("Q89 [NET+/CCNA]", "A technician wants to test if a remote server on port 443 is accepting connections. Which tool is most appropriate?",
         "A) ping  B) traceroute  C) telnet 10.0.0.1 443  D) nslookup",
         "C – 'telnet IP port' tests TCP connectivity to a specific port. Although Telnet is insecure for management, it can test if a service is listening on a port. 'ping' only tests ICMP reachability, not specific ports."),
        ("Q90 [CCNA]", "What does the 'encapsulation dot1q 20 native' command indicate on a subinterface?",
         "A) VLAN 20 is a native VLAN and frames arrive untagged  B) VLAN 20 is tagged with 802.1Q  C) The subinterface is in VLAN 20 access mode  D) VLAN 20 is a voice VLAN",
         "A – The 'native' keyword means traffic for VLAN 20 arrives on this trunk without an 802.1Q tag (native VLAN behavior). Without 'native', the subinterface expects tagged frames with VLAN ID 20."),
        ("Q91 [NET+]", "Which IEEE standard defines EtherChannel / Link Aggregation?",
         "A) 802.3af  B) 802.3ad  C) 802.1Q  D) 802.1D",
         "B – IEEE 802.3ad defines Link Aggregation (EtherChannel), allowing multiple physical links to be combined into one logical link. LACP is defined within 802.3ad. 802.1Q = VLANs; 802.1D = STP; 802.3af = PoE."),
        ("Q92 [CCNA]", "Which of the following correctly describes OSPF area types: stub area vs. totally stubby area?",
         "A) Stub blocks Type 5 LSAs; totally stubby blocks Type 3, 4, and 5 LSAs  B) They are the same  C) Stub blocks Type 3 LSAs only  D) Totally stubby blocks Type 1 and 2 LSAs",
         "A – A stub area blocks Type 5 external LSAs. A totally stubby area (Cisco proprietary) also blocks Type 3 and Type 4 LSAs, leaving only a default route. This reduces the LSDB size in spoke areas."),
        ("Q93 [NET+/CCNA]", "Which syslog severity level indicates a system is unusable?",
         "A) Level 0 – Emergency  B) Level 1 – Alert  C) Level 2 – Critical  D) Level 3 – Error",
         "A – Syslog Level 0 (Emergency) means the system is unusable. Levels: 0=Emergency, 1=Alert, 2=Critical, 3=Error, 4=Warning, 5=Notice, 6=Informational, 7=Debugging. Lower numbers = more severe."),
        ("Q94 [CCNA]", "What is the purpose of the 'ip ospf priority' command?",
         "A) Set the OSPF process priority in the OS  B) Influence DR/BDR election – higher priority wins (0 = never elected)  C) Set the administrative distance  D) Configure OSPF metric",
         "B – On multi-access networks, OSPF holds a DR/BDR election. The router with the highest OSPF priority (default 1) becomes DR. If priorities tie, the highest router-id wins. Priority 0 means never elected as DR/BDR."),
        ("Q95 [NET+]", "A company's email server sends messages using which protocol, and on which port?",
         "A) POP3, TCP 110  B) SMTP, TCP 25 or 587  C) IMAP, TCP 143  D) HTTP, TCP 80",
         "B – SMTP (Simple Mail Transfer Protocol) is used for sending email between servers and from clients to servers. Port 25 is server-to-server. Port 587 is the submission port for client-to-server (authenticated). POP3/IMAP are for receiving email."),
        ("Q96 [CCNA]", "What is the first step in the OSPF neighbor adjacency process?",
         "A) Exchange of DBD packets  B) Sending Hello packets to 224.0.0.5  C) Synchronizing the LSDB  D) Electing DR/BDR",
         "B – OSPF begins neighbor discovery by sending Hello packets to the all-OSPF-routers multicast address 224.0.0.5. Hellos contain router-id, area-id, hello/dead intervals, and authentication. Matching parameters form the basis for neighbor adjacency."),
        ("Q97 [NET+/CCNA]", "Which of the following technologies provides redundant default gateways without requiring client reconfiguration?",
         "A) STP  B) VRRP  C) VPN  D) LACP",
         "B – VRRP (Virtual Router Redundancy Protocol) is an open-standard FHRP (First Hop Redundancy Protocol) that presents a virtual IP and MAC to hosts. If the active router fails, the standby automatically takes over transparently."),
        ("Q98 [CCNA]", "Which command on a Cisco router creates a loopback interface with IP 1.1.1.1/32?",
         "A) interface loopback 0 → ip address 1.1.1.1 255.255.255.255  B) interface loop 1.1.1.1  C) ip loopback 1.1.1.1/32  D) loopback-interface 0 address 1.1.1.1",
         "A – 'interface loopback 0' creates a logical loopback interface that is always up. 'ip address 1.1.1.1 255.255.255.255' assigns the /32 address. Loopbacks are commonly used as router-ids and for testing."),
        ("Q99 [NET+]", "Which of the following WAN technologies uses labels to forward packets instead of routing table lookups at each hop?",
         "A) Frame Relay  B) MPLS  C) DSL  D) PPPoE",
         "B – MPLS (Multiprotocol Label Switching) adds short labels to packets at the ingress edge. Interior routers (P-routers) forward based on labels (not full IP lookups), enabling fast forwarding and traffic engineering."),
        ("Q100 [CCNA]", "A network engineer needs to verify that CDP is discovering neighbors on a specific interface. Which command is used?",
         "A) show cdp  B) show cdp neighbors detail  C) show cdp interface  D) debug cdp packets",
         "B – 'show cdp neighbors detail' shows all CDP neighbors including hostname, platform, IOS version, management IP, capabilities, and interface. 'show cdp neighbors' shows a summary. 'show cdp interface' shows per-interface CDP status."),
    ]

    all_questions = qs + more_qs + rest_qs
    for (qn, question, options, answer) in all_questions:
        p = doc.add_paragraph()
        run = p.add_run(f"{qn}: {question}")
        run.font.name = FONT_BODY
        run.font.size = Pt(10)
        run.font.bold = True
        run.font.color.rgb = C_BLACK
        p.paragraph_format.space_before = Pt(6)
        set_line_spacing(p)
        p2 = doc.add_paragraph()
        run2 = p2.add_run(options)
        run2.font.name = FONT_BODY
        run2.font.size = Pt(10)
        run2.font.italic = True
        run2.font.color.rgb = C_BLACK
        set_line_spacing(p2)
        p3 = doc.add_paragraph()
        run3 = p3.add_run(f"Answer: {answer}")
        run3.font.name = FONT_BODY
        run3.font.size = Pt(10)
        run3.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
        set_line_spacing(p3)
        p3.paragraph_format.space_after = Pt(4)

    add_h2(doc, "CLI Command Reference Cheat Sheet")
    add_h3_raw(doc, "Basic IOS Commands")
    code_block(doc, "enable | conf t | hostname X | no ip domain-lookup | copy run start | show run | show ver | reload | erase startup-config")
    add_h3_raw(doc, "Interface Configuration")
    code_block(doc, "interface g0/0 | ip address X.X.X.X M.M.M.M | no shutdown | shutdown | description TEXT | duplex full | speed 1000 | show ip int brief | show interfaces")
    add_h3_raw(doc, "VLAN and Switching")
    code_block(doc, "vlan 10 | name X | switchport mode access | switchport access vlan 10 | switchport mode trunk | switchport trunk allowed vlan 10,20 | switchport trunk native vlan 99 | show vlan brief | show interfaces trunk | show mac address-table")
    add_h3_raw(doc, "Routing – Static and Dynamic")
    code_block(doc, "ip route NET MASK NHOP [AD] | ip route 0.0.0.0 0.0.0.0 NHOP | router ospf 1 | router-id X.X.X.X | network NET WILD area 0 | router eigrp 100 | network NET WILD | no auto-summary | show ip route | show ip ospf neighbor | show ip eigrp topology")
    add_h3_raw(doc, "Security Commands")
    code_block(doc, "access-list 10 permit NET WILD | access-list 100 permit tcp SRC WILD DST WILD eq PORT | ip access-group ACL in|out | ip dhcp snooping | ip dhcp snooping vlan X | ip dhcp snooping trust | ip arp inspection vlan X | switchport port-security | switchport port-security maximum N | switchport port-security mac-address sticky | switchport port-security violation shutdown")
    add_h3_raw(doc, "Troubleshooting Commands")
    code_block(doc, "ping X.X.X.X | ping X source INT | traceroute X | show ip interface brief | show interfaces g0/0 | show ip route | show ip ospf neighbor | show ip nat translations | show vlan brief | show spanning-tree | show port-security | debug ip ospf events | undebug all")

    add_h2(doc, "Study Schedules")
    add_h3_raw(doc, "8-Week Intensive Plan")
    make_table(doc,
        ["Week", "Days", "Topics", "Labs", "Hours/Day"],
        [
            ["1", "Mon-Sun", "Ch1-2: Setup, OSI, Ethernet", "Labs 1.1, 2.1", "3-4h"],
            ["2", "Mon-Sun", "Ch3: Subnetting, IPv6", "Lab 3.1 + 10 practice subnet problems", "3-4h"],
            ["3", "Mon-Sun", "Ch4: Devices, DHCP, NAT, DNS", "Lab 4.1", "3-4h"],
            ["4", "Mon-Sun", "Ch5: Switching, VLANs, STP", "Labs 5.1-5.3, Lab 4 (EtherChannel)", "3-4h"],
            ["5", "Mon-Sun", "Ch6-7: Static routing, OSPF, EIGRP", "Labs 6.1, 7.1, 8", "3-4h"],
            ["6", "Mon-Sun", "Ch8-9: Wireless, WAN, Security, ACLs", "Labs 9.1, 9.2, 11", "3-4h"],
            ["7", "Mon-Sun", "Ch10: Automation, SNMP, APIs", "Labs 12, 13, 14 scenarios", "3-4h"],
            ["8", "Mon-Sun", "Ch11-12: Capstone lab, practice exams", "Lab 15 capstone + 100 Qs", "4-6h"],
        ]
    )
    add_h3_raw(doc, "12-Week Standard Plan")
    make_table(doc,
        ["Weeks", "Topics", "Goal"],
        [
            ["1-2", "Chapters 1-2", "Solid OSI/TCP-IP foundation; CLI navigation confident"],
            ["3-4", "Chapter 3 – Deep subnetting", "Subnet any address in under 2 minutes"],
            ["5-6", "Chapters 4-5", "Configure DHCP, NAT, VLANs, trunking from scratch"],
            ["7-8", "Chapters 6-7", "Static routing + OSPF + EIGRP labs completed"],
            ["9-10", "Chapters 8-9", "Wireless WPA2/WPA3 + all security features"],
            ["11", "Chapter 10", "Automation concepts; Python Netmiko example running"],
            ["12", "Chapters 11-12", "All 15 labs + 100 practice questions; mock exams"],
        ]
    )
    add_h3_raw(doc, "16-Week Relaxed Plan")
    make_table(doc,
        ["Weeks", "Topics", "Daily Time"],
        [
            ["1-2", "Ch1: Lab setup, CLI", "1-1.5h/day"],
            ["3-4", "Ch2: OSI, TCP/IP, Ethernet", "1-1.5h/day"],
            ["5-6", "Ch3: Subnetting mastery", "1-1.5h/day"],
            ["7-8", "Ch4: Protocols, DHCP, NAT", "1-1.5h/day"],
            ["9-10", "Ch5: Switching, VLANs, STP", "1-1.5h/day"],
            ["11-12", "Ch6-7: Routing protocols", "1-1.5h/day"],
            ["13", "Ch8-9: Wireless, Security", "1-1.5h/day"],
            ["14", "Ch10: Automation", "1-1.5h/day"],
            ["15", "Ch11: All labs", "2-3h/day"],
            ["16", "Ch12: Exam prep + mock exams", "2-3h/day"],
        ]
    )
    pb(doc)


# ── Appendices ───────────────────────────────────────────────

def appendix_a(doc):
    global _ch
    _ch = [0, 0, 0]
    add_h1_raw(doc, "Appendix A: Lab .pka File Download Instructions")
    body(doc, "All 15 Packet Tracer Activity files referenced in this tutorial can be downloaded from Cisco NetAcad. Follow the instructions below to access them.")
    numbered(doc, "Go to https://www.netacad.com and log in (free account required).")
    numbered(doc, "Enroll in any of these free courses: 'Introduction to Networks', 'Switching, Routing, and Wireless Essentials', or 'Enterprise Networking, Security, and Automation'.")
    numbered(doc, "Navigate to the course labs sections or use the search function within the course.")
    numbered(doc, "Download .pka files by clicking the lab link and selecting 'Download' or 'Open in Packet Tracer'.")
    body(doc, "Alternative source: https://www.packettracernetwork.com – community-uploaded labs with similar topologies.")
    make_table(doc,
        ["Lab #", "Suggested Filename", "Corresponding Course", "Description"],
        [
            ["Lab 1.1", "Lab_1_1_PC_Switch_Ping.pka", "ITN Chapter 1", "Basic two-PC switch connectivity"],
            ["Lab 2.1", "Lab_2_1_Star_Topology.pka", "ITN Chapter 2", "4-PC star with MAC table observation"],
            ["Lab 3.1", "Lab_3_1_IPv4_IPv6_Dual_Stack.pka", "ITN Chapter 8", "Dual-stack IPv4 and IPv6 on routers"],
            ["Lab 4.1", "Lab_4_1_DHCP_NAT.pka", "ITN Chapter 7", "DHCP server and NAT overload"],
            ["Lab 5.1-5.3", "Lab_5_VLANs_Trunking_ROAS.pka", "SRWE Chapter 2-4", "VLANs, trunking, router-on-a-stick"],
            ["Lab 6.1", "Lab_6_1_Static_Routing.pka", "SRWE Chapter 13", "3-router static routing"],
            ["Lab 7.1", "Lab_7_1_OSPF_Single_Area.pka", "ENSA Chapter 1", "OSPF single area adjacency"],
            ["Lab 7.2", "Lab_7_2_OSPF_Multi_Area.pka", "ENSA Chapter 2", "OSPF multi-area with ABRs"],
            ["Lab 8.1", "Lab_8_1_Wireless_WPA2.pka", "SRWE Chapter 7", "Wireless AP with WPA2"],
            ["Lab 9.1", "Lab_9_1_ACL_Standard_Extended.pka", "ENSA Chapter 4", "Standard and extended ACL configuration"],
            ["Lab 10.1", "Lab_10_1_SNMP_Syslog_IPSLA.pka", "ENSA Chapter 5", "SNMP, Syslog, IP SLA"],
            ["Lab 11 Cap", "Lab_11_15_Enterprise_Capstone.pka", "ENSA Final PT", "Full enterprise capstone network"],
            ["Lab 12", "Lab_12_Monitoring.pka", "ENSA Chapter 5", "Network monitoring tools"],
            ["Lab 13", "Lab_13_GRE_OSPF.pka", "ENSA Chapter 3", "GRE tunnel with OSPF"],
            ["Lab 14", "Lab_14_Troubleshooting.pka", "SRWE/ENSA", "5 troubleshooting scenarios"],
        ]
    )
    pb(doc)

def appendix_b(doc):
    add_h1_raw(doc, "Appendix B: Glossary of Networking Terms")
    body(doc, "This glossary contains over 300 essential networking terms. Use it as a quick reference when encountering unfamiliar terminology.")

    terms = [
        ("AAA", "Authentication, Authorization, and Accounting – framework for controlling network access"),
        ("ABR", "Area Border Router – OSPF router connecting multiple areas"),
        ("ACL", "Access Control List – ordered set of permit/deny rules applied to interfaces"),
        ("AD", "Administrative Distance – trustworthiness of a routing information source (0-255, lower = trusted)"),
        ("ADSL", "Asymmetric DSL – Internet access with higher download than upload speeds"),
        ("AES", "Advanced Encryption Standard – symmetric block cipher used in WPA2/WPA3 and IPsec"),
        ("ARP", "Address Resolution Protocol – resolves IPv4 to MAC addresses on a local network"),
        ("ASBR", "Autonomous System Boundary Router – redistributes external routes into OSPF"),
        ("ASN", "Autonomous System Number – identifier for a routing domain"),
        ("ATM", "Asynchronous Transfer Mode – cell-based WAN technology, largely replaced by IP"),
        ("BGP", "Border Gateway Protocol – the Internet routing protocol; EGP; path-vector"),
        ("BID", "Bridge ID – Switch priority (16-bit) + MAC (48-bit) used in STP root election"),
        ("BPDU", "Bridge Protocol Data Unit – STP control frame for topology exchange"),
        ("BSS", "Basic Service Set – wireless network area served by one AP"),
        ("CAPWAP", "Control and Provisioning of Wireless Access Points – protocol between AP and WLC"),
        ("CAM", "Content Addressable Memory – switch MAC address table hardware"),
        ("CIDR", "Classless Inter-Domain Routing – prefix notation for subnet masks (e.g., /24)"),
        ("CDP", "Cisco Discovery Protocol – Layer 2 neighbor discovery, Cisco proprietary"),
        ("CNAME", "Canonical Name – DNS alias record pointing to another hostname"),
        ("CSMA/CD", "Carrier Sense Multiple Access with Collision Detection – Ethernet media access method"),
        ("DAD", "Duplicate Address Detection – IPv6 process to verify address uniqueness"),
        ("DAI", "Dynamic ARP Inspection – security feature validating ARP against DHCP snooping table"),
        ("DHCP", "Dynamic Host Configuration Protocol – auto-assigns IP, mask, gateway, DNS to clients"),
        ("DLCI", "Data Link Connection Identifier – Frame Relay virtual circuit identifier"),
        ("DMZ", "Demilitarized Zone – network segment for publicly accessible servers"),
        ("DNS", "Domain Name System – translates domain names to IP addresses"),
        ("DORA", "Discover, Offer, Request, Acknowledge – DHCP message exchange process"),
        ("DR", "Designated Router – OSPF router elected on multi-access segments to reduce LSA flooding"),
        ("DSL", "Digital Subscriber Line – Internet access over telephone copper wiring"),
        ("DSSS", "Direct Sequence Spread Spectrum – 802.11b modulation technique"),
        ("DUAL", "Diffusing Update Algorithm – EIGRP loop-free path computation algorithm"),
        ("EAP", "Extensible Authentication Protocol – authentication framework for 802.1X"),
        ("EGP", "Exterior Gateway Protocol – routing between autonomous systems (e.g., BGP)"),
        ("EIGRP", "Enhanced Interior Gateway Routing Protocol – Cisco hybrid IGP routing protocol"),
        ("ESS", "Extended Service Set – multiple APs sharing same SSID for seamless roaming"),
        ("EUI-64", "Extended Unique Identifier 64-bit – method to create IPv6 interface ID from MAC"),
        ("FCS", "Frame Check Sequence – CRC error detection in Ethernet frame trailer"),
        ("FD", "Feasible Distance – EIGRP total metric from local router to destination"),
        ("FHRP", "First Hop Redundancy Protocol – provides default gateway redundancy (HSRP, VRRP, GLBP)"),
        ("FTTH", "Fiber to the Home – fiber optic broadband directly to premises"),
        ("GRE", "Generic Routing Encapsulation – tunneling protocol for carrying any Layer 3 protocol"),
        ("GLBP", "Gateway Load Balancing Protocol – Cisco FHRP supporting load balancing"),
        ("HSRP", "Hot Standby Router Protocol – Cisco FHRP for active/standby gateway redundancy"),
        ("HTTP", "Hypertext Transfer Protocol – TCP 80; unencrypted web protocol"),
        ("HTTPS", "HTTP Secure – HTTP over TLS; TCP 443"),
        ("ICMP", "Internet Control Message Protocol – network diagnostic (ping, traceroute)"),
        ("IDS", "Intrusion Detection System – passive monitoring and alerting on threats"),
        ("IGP", "Interior Gateway Protocol – routing within an autonomous system"),
        ("IMAP", "Internet Message Access Protocol – email retrieval leaving messages on server; TCP 143"),
        ("IOS", "Internetwork Operating System – Cisco's network device operating system"),
        ("IPS", "Intrusion Prevention System – inline blocking of network threats"),
        ("IPsec", "IP Security – suite of protocols for secure IP communication (AH, ESP, IKE)"),
        ("IPv4", "Internet Protocol version 4 – 32-bit addressing; dominant protocol suite"),
        ("IPv6", "Internet Protocol version 6 – 128-bit addressing; next-generation protocol"),
        ("ISP", "Internet Service Provider – provides Internet connectivity to customers"),
        ("LACP", "Link Aggregation Control Protocol – IEEE 802.3ad EtherChannel negotiation"),
        ("LAN", "Local Area Network – high-speed network within a single building or campus"),
        ("LLDP", "Link Layer Discovery Protocol – IEEE open standard for neighbor discovery"),
        ("LSA", "Link-State Advertisement – OSPF routing information flooding packet"),
        ("LSDB", "Link-State Database – OSPF topology database built from LSAs"),
        ("MAC", "Media Access Control – 48-bit hardware address; unique per NIC"),
        ("MAN", "Metropolitan Area Network – city-scale network"),
        ("MIB", "Management Information Base – hierarchical database of manageable objects (SNMP)"),
        ("MIMO", "Multiple Input Multiple Output – wireless antenna technology for higher throughput"),
        ("MPLS", "Multiprotocol Label Switching – label-based WAN forwarding"),
        ("MTU", "Maximum Transmission Unit – largest payload size (default Ethernet = 1500 bytes)"),
        ("MX", "Mail Exchange – DNS record identifying mail servers for a domain"),
        ("NAT", "Network Address Translation – translates private IPs to public for Internet access"),
        ("NDP", "Neighbor Discovery Protocol – IPv6 replacement for ARP; uses ICMPv6"),
        ("NGFW", "Next-Generation Firewall – stateful + IPS + application awareness"),
        ("NIC", "Network Interface Card – hardware adapter for network connectivity"),
        ("NMS", "Network Management System – software platform for SNMP-based monitoring"),
        ("NTP", "Network Time Protocol – clock synchronization; UDP 123"),
        ("OFDM", "Orthogonal Frequency Division Multiplexing – modulation used in 802.11a/g/n/ac/ax"),
        ("OFDMA", "Orthogonal Frequency Division Multiple Access – Wi-Fi 6 simultaneous multi-user transmission"),
        ("OID", "Object Identifier – unique identifier for SNMP MIB variables"),
        ("OSPF", "Open Shortest Path First – link-state IGP using Dijkstra's SPF algorithm"),
        ("PAgP", "Port Aggregation Protocol – Cisco proprietary EtherChannel negotiation"),
        ("PAT", "Port Address Translation – NAT overload; many IPs share one public IP via ports"),
        ("PDU", "Protocol Data Unit – data unit at each OSI layer (bit, frame, packet, segment, data)"),
        ("PoE", "Power over Ethernet – delivers DC power over Ethernet cable to connected devices"),
        ("POP3", "Post Office Protocol v3 – email retrieval protocol; downloads and deletes from server; TCP 110"),
        ("PPP", "Point-to-Point Protocol – WAN serial encapsulation with authentication"),
        ("PPPoE", "PPP over Ethernet – DSL authentication method"),
        ("PVST+", "Per-VLAN Spanning Tree Plus – Cisco STP running separate instance per VLAN"),
        ("QoS", "Quality of Service – traffic prioritization for latency-sensitive applications"),
        ("RA", "Router Advertisement – IPv6 ICMPv6 message from router to hosts with prefix info"),
        ("RADIUS", "Remote Authentication Dial-In User Service – AAA protocol; UDP 1812/1813"),
        ("RD", "Reported Distance – EIGRP metric advertised by a neighbor (also: Advertised Distance)"),
        ("RFC", "Request for Comments – Internet standards documents published by IETF"),
        ("RIP", "Routing Information Protocol – distance-vector IGP; max 15 hops; hop count metric"),
        ("ROAS", "Router on a Stick – inter-VLAN routing using subinterfaces on a single trunk link"),
        ("RSTP", "Rapid Spanning Tree Protocol – IEEE 802.1w; fast convergence improvement over STP"),
        ("SAN", "Storage Area Network – high-speed network for storage access"),
        ("SAE", "Simultaneous Authentication of Equals – WPA3 key exchange replacing PSK"),
        ("SDN", "Software-Defined Networking – separates control plane from data plane"),
        ("SFP", "Small Form-factor Pluggable – hot-swappable transceiver module for fiber/copper"),
        ("SLAAC", "Stateless Address AutoConfiguration – IPv6 automatic address configuration without DHCP"),
        ("SMTP", "Simple Mail Transfer Protocol – email submission and relay; TCP 25/587"),
        ("SNMP", "Simple Network Management Protocol – network monitoring protocol; UDP 161/162"),
        ("SPF", "Shortest Path First – Dijkstra's algorithm used by OSPF for route calculation"),
        ("SSH", "Secure Shell – encrypted remote management; TCP 22; replaces Telnet"),
        ("SSID", "Service Set Identifier – wireless network name"),
        ("STP", "Spanning Tree Protocol – IEEE 802.1D; prevents Layer 2 loops"),
        ("SVI", "Switch Virtual Interface – Layer 3 VLAN interface on a multilayer switch"),
        ("TACACS+", "Terminal Access Controller Access Control System Plus – AAA protocol; TCP 49"),
        ("TCP", "Transmission Control Protocol – connection-oriented, reliable transport"),
        ("TFTP", "Trivial File Transfer Protocol – simple UDP-based file transfer; UDP 69"),
        ("TLS", "Transport Layer Security – cryptographic protocol for secure communications"),
        ("TTL", "Time to Live – IPv4 field decremented by each router; packet dropped at 0"),
        ("TUNK", "Trunk port – carries multiple VLAN traffic using 802.1Q tagging"),
        ("UDP", "User Datagram Protocol – connectionless, best-effort transport"),
        ("uRPF", "Unicast Reverse Path Forwarding – anti-spoofing check on router interfaces"),
        ("VLAN", "Virtual LAN – logical broadcast domain within a switch network"),
        ("VLSM", "Variable Length Subnet Masking – using different prefix lengths within same network"),
        ("VPN", "Virtual Private Network – encrypted tunnel over public network"),
        ("VRRP", "Virtual Router Redundancy Protocol – open-standard FHRP for gateway redundancy"),
        ("WAN", "Wide Area Network – connects geographically dispersed locations"),
        ("WAP", "Wireless Access Point – provides wireless connectivity to wired LAN"),
        ("WEP", "Wired Equivalent Privacy – deprecated wireless security; broken encryption"),
        ("Wi-Fi", "Wireless Fidelity – marketing term for IEEE 802.11 wireless standards"),
        ("WLC", "Wireless LAN Controller – centrally manages lightweight APs"),
        ("WPA", "Wi-Fi Protected Access – improved wireless security over WEP"),
        ("WPA2", "Wi-Fi Protected Access 2 – CCMP/AES encryption; current standard"),
        ("WPA3", "Wi-Fi Protected Access 3 – SAE, GCMP-256; latest wireless security standard"),
        # ── Extended terms to reach 300+ ──────────────────────────
        ("802.1D", "IEEE standard for Spanning Tree Protocol (STP) – prevents Layer 2 loops"),
        ("802.1Q", "IEEE standard for VLAN tagging on trunk links – adds 4-byte tag to Ethernet frame"),
        ("802.1w", "IEEE standard for Rapid Spanning Tree Protocol (RSTP) – faster convergence than 802.1D"),
        ("802.1X", "IEEE standard for port-based Network Access Control (NAC) – uses EAP for authentication"),
        ("802.3", "IEEE standard for Ethernet – defines wired LAN physical and data link specifications"),
        ("802.3ab", "IEEE standard for Gigabit Ethernet over Cat5e/Cat6 copper (1000BASE-T)"),
        ("802.3ad", "IEEE standard for Link Aggregation (EtherChannel / LACP)"),
        ("802.3af", "IEEE standard for Power over Ethernet (PoE) – up to 15.4W per port"),
        ("802.3at", "IEEE standard for PoE+ – up to 30W per port"),
        ("802.3bt", "IEEE standard for PoE++ – up to 60W (Type 3) or 100W (Type 4) per port"),
        ("802.11a", "Wi-Fi standard – 5 GHz, up to 54 Mbps, OFDM modulation"),
        ("802.11b", "Wi-Fi standard – 2.4 GHz, up to 11 Mbps, DSSS modulation"),
        ("802.11g", "Wi-Fi standard – 2.4 GHz, up to 54 Mbps, backward compatible with 802.11b"),
        ("802.11n", "Wi-Fi 4 – dual band 2.4/5 GHz, MIMO, up to 600 Mbps"),
        ("802.11ac", "Wi-Fi 5 – 5 GHz, MU-MIMO, up to 3.5 Gbps, 80/160 MHz channels"),
        ("802.11ax", "Wi-Fi 6 – 2.4/5/6 GHz, OFDMA, MU-MIMO, up to 9.6 Gbps"),
        ("10BASE-T", "Ethernet standard – 10 Mbps over Cat3/Cat5 twisted pair (half duplex legacy)"),
        ("100BASE-TX", "Fast Ethernet – 100 Mbps over Cat5/Cat5e twisted pair"),
        ("1000BASE-T", "Gigabit Ethernet over Cat5e/Cat6 copper, up to 100 meters"),
        ("10GBASE-T", "10 Gigabit Ethernet over Cat6a/Cat7 copper, up to 100 meters"),
        ("10GBASE-SR", "10 Gigabit Ethernet over multimode fiber, up to 300 meters"),
        ("10GBASE-LR", "10 Gigabit Ethernet over single-mode fiber, up to 10 km"),
        ("Access Layer", "Network design layer connecting end devices – access switches"),
        ("Access Port", "Switch port assigned to a single VLAN; carries untagged frames"),
        ("ACK", "Acknowledgment – TCP flag confirming receipt of data segments"),
        ("Active Directory", "Microsoft directory service for user authentication and policy management (LDAP/Kerberos)"),
        ("AD DS", "Active Directory Domain Services – Windows directory service"),
        ("Address Space", "The range of memory addresses or IP addresses available in a system or protocol"),
        ("Aggregation Layer", "Network design layer between access and core – distribution switches"),
        ("AH", "Authentication Header – IPsec protocol providing integrity and authentication (no encryption)"),
        ("AJAX", "Asynchronous JavaScript and XML – web technique for background HTTP requests"),
        ("Analog", "Continuous-wave signal transmission, as opposed to digital discrete signals"),
        ("Anycast", "IPv6 address type assigned to multiple interfaces; packets routed to nearest one"),
        ("AP", "Access Point – wireless device providing LAN access via 802.11"),
        ("APIPA", "Automatic Private IP Addressing – 169.254.0.0/16; assigned when DHCP fails"),
        ("Application Gateway", "Proxy firewall that inspects application layer (Layer 7) traffic"),
        ("Application Layer", "OSI Layer 7; provides network services to end-user applications (HTTP, DNS, FTP)"),
        ("ARP Cache", "Table of recently resolved IP-to-MAC mappings, stored temporarily in RAM"),
        ("ARP Poisoning", "Attack injecting false ARP replies to redirect traffic through attacker's device (MITM)"),
        ("Asymmetric Encryption", "Encryption using a public/private key pair (RSA, ECC) – slower but key distribution secure"),
        ("Authentication", "Verifying the identity of a user, device, or process"),
        ("Authorization", "Granting or denying access to resources after successful authentication"),
        ("Backbone", "High-capacity central network infrastructure connecting all segments"),
        ("Bandwidth", "Maximum data transfer capacity of a network link, measured in bps"),
        ("Bandwidth-Delay Product", "Metric = bandwidth × RTT; determines optimal TCP window size"),
        ("BCAP", "Broadcast, unknown unicast, and multicast – types of flooding traffic in switches"),
        ("BGP Route Reflector", "BGP peer that re-advertises iBGP routes, avoiding full mesh requirement"),
        ("Binary", "Base-2 number system; fundamental to IP addressing and subnetting"),
        ("Bit", "Binary digit; smallest unit of digital data (0 or 1)"),
        ("Bluetooth", "Short-range wireless PAN technology – IEEE 802.15.1; up to ~10-100 meters"),
        ("Boot ROM", "ROMMON or ROM bootstrap – executes first during router/switch power-on"),
        ("BOOTP", "Bootstrap Protocol – predecessor to DHCP; provides IP to diskless workstations"),
        ("Bottleneck", "Network point where congestion or limited bandwidth constrains overall performance"),
        ("Bridge", "Layer 2 device dividing collision domains; precursor to modern switches"),
        ("Broadcast", "Frame or packet addressed to all devices (IPv4: 255.255.255.255 or subnet broadcast)"),
        ("Broadcast Domain", "Network area where broadcasts are forwarded; limited by routers and VLANs"),
        ("Buffer", "Memory area holding data temporarily during transfer between devices"),
        ("Bus Topology", "Network where all devices share a single cable segment; all see all traffic"),
        ("Byte", "8 bits; fundamental unit of digital storage and network addressing"),
        ("CA", "Certificate Authority – trusted entity that issues and signs digital certificates"),
        ("CAT5e", "Category 5 enhanced – supports 1 Gbps at 100m, 100 MHz bandwidth"),
        ("CAT6", "Category 6 – supports 10 Gbps at 55m, 250 MHz bandwidth"),
        ("CAT6A", "Category 6 Augmented – supports 10 Gbps at 100m, 500 MHz bandwidth"),
        ("CAT7", "Category 7 – shielded, 600 MHz, 10 Gbps; uses GG45 or TERA connectors"),
        ("CAT8", "Category 8 – 2000 MHz, 25/40 Gbps at 30m; for data center use"),
        ("CCMP", "Counter Mode with CBC-MAC Protocol – AES-based encryption used in WPA2"),
        ("CDMA", "Code Division Multiple Access – wireless cellular multiplexing technology"),
        ("Cell", "Fixed 53-byte ATM data unit; also used for wireless coverage area"),
        ("Certificate", "Digital document binding a public key to an entity; signed by a CA"),
        ("CGN", "Carrier-Grade NAT – ISP-level NAT translating multiple customers behind shared public IPs"),
        ("Channel Bonding", "Combining two adjacent Wi-Fi channels for higher throughput (40/80/160 MHz)"),
        ("CHAP", "Challenge Handshake Authentication Protocol – PPP auth using MD5 hash challenge"),
        ("Checksum", "Error detection value calculated from data; used in TCP, UDP, IP headers"),
        ("CIR", "Committed Information Rate – guaranteed bandwidth in Frame Relay / MPLS services"),
        ("Classful Routing", "Routing that assumes default subnet masks for address classes A/B/C"),
        ("Classless Routing", "Routing that uses CIDR prefix lengths, not default class masks (OSPF, EIGRP, BGP)"),
        ("CLI", "Command-Line Interface – text-based interface for configuring network devices"),
        ("Coaxial Cable", "Cable with central conductor, insulation, shield, and jacket; used in cable TV and older Ethernet"),
        ("Collision Domain", "Network segment where simultaneous transmissions cause collisions; limited by switches"),
        ("Community String", "SNMP v1/v2c password used for authentication (read-only or read-write)"),
        ("Compression", "Reducing data size for efficient storage or transmission"),
        ("Confederation", "BGP scaling technique splitting AS into sub-ASes to reduce full mesh iBGP requirement"),
        ("Configuration Register", "Cisco router 4-digit hex value determining boot behavior (e.g., 0x2102 = normal boot)"),
        ("Congestion", "Network condition where demand exceeds capacity, causing delays and drops"),
        ("Connectionless", "Protocol that sends data without establishing a session (e.g., UDP, IP)"),
        ("Connection-Oriented", "Protocol establishing a session before data transfer (e.g., TCP with 3-way handshake)"),
        ("Console Cable", "Rollover cable connecting PC serial/USB port to router/switch console port for management"),
        ("Core Layer", "High-speed network backbone layer in hierarchical design"),
        ("CRC", "Cyclic Redundancy Check – error detection algorithm used in Ethernet FCS"),
        ("CSMA/CA", "Carrier Sense Multiple Access with Collision Avoidance – used in 802.11 Wi-Fi"),
        ("Cut-Through Switching", "Switch forwarding mode that begins forwarding after reading destination MAC (lower latency)"),
        ("Data Center", "Facility housing servers, storage, and networking equipment at scale"),
        ("Data Link Layer", "OSI Layer 2 – handles framing, MAC addressing, error detection on physical links"),
        ("Data Plane", "Network component responsible for forwarding packets based on forwarding table decisions"),
        ("DCE", "Data Communications Equipment – WAN device providing clocking (e.g., CSU/DSU)"),
        ("Default Route", "Route 0.0.0.0/0 – matches all destinations not in routing table (gateway of last resort)"),
        ("Denial of Service", "DoS attack – floods target with traffic to exhaust resources and disrupt service"),
        ("DES", "Data Encryption Standard – 56-bit symmetric cipher; now considered insecure"),
        ("DHCP Relay", "Feature forwarding DHCP broadcasts as unicast to a DHCP server on another subnet"),
        ("DHCP Scope", "Range of IP addresses a DHCP server can assign to clients"),
        ("Digital Certificate", "Electronic document using digital signature to prove ownership of a public key"),
        ("Distributed Denial of Service", "DDoS – DoS attack using multiple compromised systems (botnet) to overwhelm target"),
        ("Distribution Layer", "Network design layer providing policy, routing, and aggregation between access and core"),
        ("DMZ", "Demilitarized Zone – semi-trusted network segment for public-facing servers between two firewalls"),
        ("Domain", "Group of computers managed under a common namespace (DNS domain or Windows AD domain)"),
        ("DRother", "OSPF router on multi-access network that is neither DR nor BDR"),
        ("DSP", "Digital Signal Processor – used in VoIP gateways and wireless for signal processing"),
        ("DTE", "Data Terminal Equipment – end-device side of WAN serial connection (e.g., router)"),
        ("Duplex", "Communication mode: half (one direction at a time) or full (simultaneous both directions)"),
        ("Dynamic NAT", "NAT mapping using a pool of public IPs, assigned on-demand from a pool"),
        ("Dynamic Routing", "Routing where protocols (OSPF, EIGRP, RIP) automatically discover and maintain routes"),
        ("E1", "European WAN standard – 2.048 Mbps; 32 channels of 64 Kbps each"),
        ("eBGP", "External BGP – BGP between routers in different autonomous systems"),
        ("Egress", "Traffic leaving a network interface or device"),
        ("Encapsulation", "Process of adding headers/trailers at each OSI layer as data moves down the stack"),
        ("Encryption", "Process of encoding data so only authorized parties can read it"),
        ("End-to-End", "Communication characteristic spanning entire network path from source to destination"),
        ("Enterprise Network", "Large organizational network with multiple sites, VLANs, routing, and security"),
        ("EoIP", "Ethernet over IP – tunneling Ethernet frames inside IP packets (MikroTik)"),
        ("Error Correction", "Mechanism for detecting and fixing transmission errors"),
        ("ESP", "Encapsulating Security Payload – IPsec protocol providing encryption, integrity, and auth"),
        ("Ethernet", "Dominant wired LAN technology (IEEE 802.3); uses CSMA/CD or full-duplex"),
        ("EtherType", "2-byte field in Ethernet frame indicating the protocol of the payload (e.g., 0x0800 = IPv4)"),
        ("EUI-48", "48-bit Extended Unique Identifier; same as MAC address format"),
        ("Failover", "Automatic switching to a backup system or path when primary fails"),
        ("Fast Ethernet", "100 Mbps Ethernet (100BASE-TX); common on older network devices"),
        ("FHSS", "Frequency Hopping Spread Spectrum – wireless modulation hopping across frequencies"),
        ("Fiber Channel", "High-speed SAN protocol for block storage access"),
        ("FQDN", "Fully Qualified Domain Name – complete hostname including all domain labels (e.g., www.cisco.com.)"),
        ("Fragment", "Portion of an IP packet created when a packet exceeds the MTU of a network"),
        ("Frame", "Layer 2 PDU containing header (destination/source MAC, EtherType), payload, and FCS"),
        ("Frame Relay", "Legacy WAN packet-switching technology using virtual circuits (PVCs) – replaced by MPLS"),
        ("Frequency", "Number of signal cycles per second, measured in Hz; determines wireless channel"),
        ("Full Duplex", "Simultaneous two-way communication; no collisions; modern Ethernet default"),
        ("Gateway", "Network device connecting networks; default gateway is the router exit to other networks"),
        ("GBPS", "Gigabits per second – data rate unit (1 Gbps = 1,000 Mbps = 1,000,000 Kbps)"),
        ("GCMP", "Galois/Counter Mode Protocol – encryption used in WPA3 (stronger than CCMP)"),
        ("Gigabit Ethernet", "1 Gbps Ethernet; 1000BASE-T over copper, 1000BASE-SX/LX over fiber"),
        ("GNS3", "Graphical Network Simulator 3 – open-source network emulator for real IOS images"),
        ("GPS", "Global Positioning System – used in network timing for highly accurate NTP stratum-1 sources"),
        ("GUI", "Graphical User Interface – visual management interface (e.g., Cisco ASDM, DNA Center)"),
        ("Half Duplex", "Communication where only one side transmits at a time; used with hubs and legacy Ethernet"),
        ("Hardware Address", "MAC address – 48-bit Layer 2 identifier burned into NIC (can be spoofed in software)"),
        ("Hash", "One-way mathematical function producing fixed-length digest; used in passwords, integrity checks"),
        ("HDLC", "High-Level Data Link Control – default serial encapsulation on Cisco routers"),
        ("Hello Packet", "OSPF/EIGRP control packet for neighbor discovery and keepalive"),
        ("Hexadecimal", "Base-16 number system (0-9, A-F); used in MAC addresses, IPv6 addresses, VLANs"),
        ("Hierarchical Design", "Three-layer network model: access, distribution, core – improves scalability"),
        ("High Availability", "Design goal ensuring systems remain operational through redundancy and failover"),
        ("Hop", "Each router traversed between source and destination; TTL decrements one per hop"),
        ("Hop Count", "Number of routers between source and destination; RIP metric"),
        ("Host", "Any end device with an IP address (PC, server, printer, phone)"),
        ("Host Route", "Route with /32 (IPv4) or /128 (IPv6) prefix matching a single IP address"),
        ("Hping", "Network testing tool for custom packet crafting; used in security testing"),
        ("Hub", "Layer 1 device; all ports share collision domain; broadcasts to all ports; legacy technology"),
        ("HTTPS", "Hypertext Transfer Protocol Secure – HTTP over TLS; TCP port 443"),
        ("Hybrid Topology", "Network combining two or more topologies (e.g., star-bus, star-ring)"),
        ("iBGP", "Internal BGP – BGP between routers within the same autonomous system"),
        ("ICMP Redirect", "ICMP message from router to host suggesting a better gateway for a destination"),
        ("IEEE", "Institute of Electrical and Electronics Engineers – publishes 802.x networking standards"),
        ("IETF", "Internet Engineering Task Force – develops Internet standards (RFCs)"),
        ("IKE", "Internet Key Exchange – IPsec protocol for negotiating security associations and keys"),
        ("Infrastructure Mode", "Wi-Fi mode using an access point (BSS) – most common deployment"),
        ("Ingress", "Traffic entering a network interface or device"),
        ("Integrity", "Security property ensuring data has not been modified in transit (via hash/HMAC)"),
        ("Interface", "Physical or logical port on a network device (e.g., GigabitEthernet0/0, VLAN 10 SVI)"),
        ("Internet", "Global public IP network connecting billions of devices via BGP routing"),
        ("Internetwork", "Multiple interconnected networks – the basis of the Internet"),
        ("IP", "Internet Protocol – Layer 3 protocol providing logical addressing and routing"),
        ("IP Address", "32-bit (IPv4) or 128-bit (IPv6) logical address identifying a network interface"),
        ("IP SLA", "IP Service Level Agreement – Cisco feature for proactive network monitoring and performance testing"),
        ("IPAM", "IP Address Management – tools for planning, tracking, and managing IP address space"),
        ("IPSec Transport Mode", "IPsec mode protecting only the payload; original IP header preserved"),
        ("IPSec Tunnel Mode", "IPsec mode encapsulating entire original IP packet in new IP header; used for site-to-site VPN"),
        ("IS-IS", "Intermediate System to Intermediate System – link-state IGP; used in ISP core networks"),
        ("iSCSI", "Internet SCSI – SAN protocol carrying SCSI commands over TCP/IP"),
        ("ISL", "Inter-Switch Link – Cisco proprietary VLAN trunking; replaced by 802.1Q"),
        ("Jitter", "Variation in packet delay; critical metric for VoIP and video quality"),
        ("JSON", "JavaScript Object Notation – lightweight data format for REST APIs and configuration"),
        ("Jumbo Frame", "Ethernet frame with MTU larger than 1500 bytes (up to 9000 bytes); used in data centers"),
        ("Kerberos", "Authentication protocol using tickets; used in Windows Active Directory"),
        ("L2TP", "Layer 2 Tunneling Protocol – VPN protocol often combined with IPsec for security"),
        ("Latency", "Delay in transmitting data across a network; measured in milliseconds"),
        ("LDAP", "Lightweight Directory Access Protocol – protocol for querying directory services (Active Directory)"),
        ("Leased Line", "Dedicated point-to-point WAN circuit with guaranteed bandwidth"),
        ("Link-State", "Routing protocol type building full topology map and running SPF (OSPF, IS-IS)"),
        ("Load Balancer", "Device distributing traffic across multiple servers for scalability and redundancy"),
        ("Loopback", "Virtual interface always in up/up state; used for router-id and management"),
        ("Loss", "Percentage of packets dropped in transmission; key QoS metric"),
        ("LSP", "Label Switched Path – MPLS predetermined forwarding path between ingress and egress PEs"),
        ("Management Plane", "Network component responsible for device management traffic (SSH, SNMP, Syslog)"),
        ("MBPS", "Megabits per second – data rate unit (1 Mbps = 1,000 Kbps)"),
        ("MD5", "Message Digest 5 – hash algorithm producing 128-bit digest; used in OSPF/EIGRP auth"),
        ("Media", "Physical medium transmitting network signals (copper, fiber, radio waves)"),
        ("Mesh Topology", "Network where every device connects directly to every other device (full mesh)"),
        ("Microsegmentation", "Network architecture where each device gets its own dedicated switch port and collision domain"),
        ("MIMO", "Multiple Input Multiple Output – multiple antenna technology increasing Wi-Fi throughput"),
        ("Mirror Port", "Switch port receiving a copy of all traffic from specified ports for analysis (SPAN)"),
        ("MMTA", "Media Access Control – Layer 2 address uniquely identifying a network interface"),
        ("Modem", "Modulator/Demodulator – converts digital signals to analog for transmission over telephone/cable"),
        ("Multicast", "One-to-many packet delivery to group members; uses Class D IPv4 (224.0.0.0/4) or FF00::/8 IPv6"),
        ("Multiplexing", "Combining multiple signals onto a single channel (TDM, FDM, WDM)"),
        ("Nameserver", "DNS server authoritative for a domain zone"),
        ("NAT64", "Translation between IPv6 and IPv4 addresses enabling coexistence"),
        ("NBMA", "Non-Broadcast Multi-Access – WAN network type (Frame Relay) requiring static neighbor mapping"),
        ("NDP", "Neighbor Discovery Protocol – IPv6 equivalent of ARP; uses ICMPv6 NS/NA/RA/RS messages"),
        ("NetBIOS", "Legacy Windows networking protocol for name resolution and session services"),
        ("NetFlow", "Cisco technology collecting IP traffic flow data for analysis and billing"),
        ("Network Address", "IP address with all host bits set to 0; identifies the network (not assignable to hosts)"),
        ("Network Layer", "OSI Layer 3 – handles logical addressing (IP), routing, and fragmentation"),
        ("Next-Hop", "IP address of the neighboring router to forward packets toward a destination"),
        ("NHRP", "Next Hop Resolution Protocol – used in DMVPN to discover spoke router addresses"),
        ("NIST", "National Institute of Standards and Technology – publishes cybersecurity frameworks"),
        ("Node", "Any device connected to a network (host, router, switch, AP)"),
        ("Non-Contiguous Network", "Discontiguous subnets of same major network separated by a different major network"),
        ("Nonrepudiation", "Security principle ensuring a party cannot deny having performed an action (digital signatures)"),
        ("NSS", "Name Service Switch – Linux mechanism for resolving names via DNS, files, or other sources"),
        ("NVRAM", "Non-Volatile RAM – stores startup-config on Cisco devices; survives power off"),
        ("OAM", "Operations, Administration, and Management – network management framework"),
        ("OFDMA", "Orthogonal Frequency Division Multiple Access – Wi-Fi 6 technology enabling simultaneous multi-user transmission"),
        ("ONU", "Optical Network Unit – subscriber-side device in fiber broadband (GPON) deployments"),
        ("Open Standard", "Technical specification available to the public without licensing fees (e.g., IEEE, IETF)"),
        ("Out-of-Band Management", "Managing devices via a separate dedicated management network, not in-band data network"),
        ("Overlay Network", "Virtual network built on top of existing physical network infrastructure (VXLAN, GRE, VPN)"),
        ("Packet", "Layer 3 PDU containing IP header and payload"),
        ("Packet Loss", "Percentage of packets that fail to reach destination; degrades VoIP and streaming"),
        ("PAN", "Personal Area Network – very short-range network (Bluetooth, Zigbee); up to 10 meters"),
        ("PAP", "Password Authentication Protocol – PPP auth sending credentials in cleartext; insecure"),
        ("Partial Mesh", "Network topology where only some devices have direct connections to each other"),
        ("Path Vector", "BGP routing protocol type; uses AS_PATH attribute to prevent routing loops"),
        ("PDU", "Protocol Data Unit – data unit at each OSI layer: bit, frame, packet, segment, data"),
        ("Peering", "BGP relationship between ISPs or networks exchanging routing information"),
        ("Ping", "ICMP echo test verifying IP reachability; measures RTT"),
        ("PKI", "Public Key Infrastructure – framework of CAs, certificates, and keys for encryption"),
        ("Plaintext", "Unencrypted data; readable without any decryption key"),
        ("Point-to-Point", "Network or link connecting exactly two devices; no shared medium"),
        ("Poison Reverse", "RIP loop prevention: advertising routes back with infinite metric (16) to the source"),
        ("POP", "Point of Presence – ISP facility providing local Internet access"),
        ("Port", "TCP/UDP port number (0-65535) identifying a service or application on a host"),
        ("Port Channel", "Logical interface representing a bundle of physical EtherChannel links"),
        ("Port Mirroring", "Copying switch port traffic to a monitoring port (SPAN/RSPAN)"),
        ("POTS", "Plain Old Telephone System – traditional analog telephone network"),
        ("PPP", "Point-to-Point Protocol – WAN encapsulation with authentication (PAP/CHAP) and multilink"),
        ("Prefix", "IP network address combined with CIDR notation (e.g., 192.168.1.0/24)"),
        ("Priority Queue", "QoS mechanism giving certain traffic preferential forwarding treatment"),
        ("Private IP", "IP address from RFC 1918 ranges (10/8, 172.16/12, 192.168/16); not Internet-routable"),
        ("Protocol", "Set of rules governing communication between network devices"),
        ("Protocol Stack", "Layered implementation of network protocols (TCP/IP stack)"),
        ("Proxy ARP", "Router responding to ARP requests on behalf of hosts in another network segment"),
        ("PSTN", "Public Switched Telephone Network – global circuit-switched voice network"),
        ("Public IP", "Internet-routable IP address assigned by IANA/RIR/ISP"),
        ("QAM", "Quadrature Amplitude Modulation – modulation technique used in cable and Wi-Fi"),
        ("QoS", "Quality of Service – mechanisms prioritizing network traffic to ensure performance SLAs"),
        ("Queue", "Buffer holding packets waiting to be transmitted; used in QoS shaping/policing"),
        ("RADIUS", "Remote Authentication Dial-In User Service – AAA protocol; UDP 1812/1813"),
        ("RAM", "Random Access Memory – volatile memory on routers/switches holding running-config and routing tables"),
        ("RDP", "Remote Desktop Protocol – Microsoft protocol for remote GUI access; TCP 3389"),
        ("Redistribution", "Taking routes from one routing protocol and injecting them into another"),
        ("Redundancy", "Duplicate systems, links, or devices ensuring continued operation after failure"),
        ("Relay Agent", "Device forwarding DHCP/BOOTP requests from clients to server on another subnet"),
        ("Replay Attack", "Attacker records and retransmits legitimate data to gain unauthorized access"),
        ("Resiliency", "Network ability to recover and maintain operations after a failure"),
        ("Ring Topology", "Network where devices connect in a closed loop; data travels in one direction (token ring)"),
        ("RMON", "Remote Network Monitoring – SNMP extension for collecting detailed traffic statistics"),
        ("ROM", "Read-Only Memory – stores POST and bootstrap code on Cisco devices"),
        ("Root Bridge", "STP-designated switch from which all other STP paths are calculated (lowest BID wins)"),
        ("Routed Port", "Layer 3 switch interface configured with an IP address (no VLAN membership)"),
        ("Router-on-a-Stick", "Inter-VLAN routing using a single trunk link to a router with subinterfaces (ROAS)"),
        ("Routing Protocol", "Protocol enabling routers to exchange network reachability information"),
        ("RTT", "Round Trip Time – time for packet to travel from source to destination and back"),
        ("S/MIME", "Secure/Multipurpose Internet Mail Extensions – email encryption and digital signing"),
        ("SCP", "Secure Copy Protocol – encrypted file transfer over SSH; replacement for rcp"),
        ("Segment", "Layer 4 TCP PDU; also a network segment sharing the same collision domain"),
        ("Serial Interface", "WAN interface using synchronous serial transmission (T1, T3, Frame Relay)"),
        ("Server", "Network device providing services (web, DNS, DHCP, file) to clients"),
        ("SHA", "Secure Hash Algorithm – hash function family (SHA-1, SHA-256, SHA-512); used in TLS, IPsec"),
        ("Signaling", "Process of establishing, maintaining, and tearing down network connections or sessions"),
        ("SIEM", "Security Information and Event Management – aggregates and correlates security log data"),
        ("Single-Mode Fiber", "Fiber with small core (9 µm); carries one light mode; longer distances up to 80+ km"),
        ("Sinkhole", "DNS-based technique redirecting malicious traffic to a controlled server for analysis"),
        ("SLA", "Service Level Agreement – contractual commitment to network performance metrics"),
        ("SLIP", "Serial Line Internet Protocol – legacy PPP predecessor; no authentication or error checking"),
        ("Smart Switch", "Managed switch with web GUI but limited CLI; between unmanaged and fully managed"),
        ("SMF", "Single-Mode Fiber – 9/125 µm; long-distance, high-bandwidth fiber optic cable"),
        ("SOHO", "Small Office/Home Office – small network deployment with broadband router, basic switch, Wi-Fi"),
        ("Source NAT", "NAT translating source IP of outbound packets (most common NAT type)"),
        ("SPAN", "Switched Port Analyzer – port mirroring technology on Cisco switches"),
        ("Split Horizon", "Routing loop prevention: do not advertise a route back out the interface it was learned on"),
        ("SSL", "Secure Sockets Layer – predecessor to TLS; provides encrypted communications (now deprecated)"),
        ("ST Connector", "Straight Tip – bayonet fiber optic connector; used in older 10BASE-FL installations"),
        ("Standard ACL", "ACL filtering by source IP only; numbered 1-99 and 1300-1999 on Cisco IOS"),
        ("Star Topology", "Network where all devices connect to a central switch or hub; most common LAN topology"),
        ("Static NAT", "One-to-one NAT mapping a specific private IP to a specific public IP permanently"),
        ("Store-and-Forward", "Switch mode receiving entire frame, checking FCS, then forwarding – eliminates corrupt frames"),
        ("Stratum", "NTP hierarchy level – stratum 0 = atomic clock; stratum 1 = server directly connected to stratum 0"),
        ("Subinterface", "Logical division of physical interface used for router-on-a-stick VLAN routing"),
        ("Subnet", "Network subdivision created by borrowing host bits for extended network prefix"),
        ("Subnetting", "Process of dividing a network into smaller subnets by extending the prefix length"),
        ("Supernetting", "Combining multiple contiguous networks into a larger block (route aggregation)"),
        ("SVI", "Switch Virtual Interface – Layer 3 VLAN interface on multilayer switch for inter-VLAN routing"),
        ("Switch", "Layer 2 device forwarding frames based on MAC addresses; creates microsegmented network"),
        ("T1", "WAN circuit standard – 1.544 Mbps; 24 DS0 channels of 64 Kbps each"),
        ("T3", "WAN circuit standard – 44.736 Mbps; 28 T1 circuits"),
        ("TCP 3-Way Handshake", "SYN → SYN-ACK → ACK process establishing TCP connection before data transfer"),
        ("TCP Window", "Amount of unacknowledged data TCP sender can transmit; controls flow"),
        ("Telnet", "Unencrypted remote management protocol; TCP port 23; replaced by SSH"),
        ("Termination", "Correct installation of connectors on cable ends to avoid impedance mismatch"),
        ("TKIP", "Temporal Key Integrity Protocol – WPA encryption; RC4-based; vulnerable; replaced by CCMP"),
        ("Token Ring", "Legacy IEEE 802.5 LAN technology using token passing for media access"),
        ("Traceroute", "Network diagnostic tool showing hop-by-hop path and latency; uses ICMP or UDP"),
        ("Transceiver", "Transmitter/receiver device; SFP module converting electrical to optical signals"),
        ("Transmission Medium", "Physical substance carrying network signals (copper, fiber, air/radio)"),
        ("Transparent Mode", "VTP switch mode not participating in VTP but forwarding VTP advertisements"),
        ("Transport Layer", "OSI Layer 4 – provides end-to-end communication (TCP reliability, UDP speed)"),
        ("Trap", "SNMP unsolicited notification from agent to NMS; UDP port 162"),
        ("Troubleshooting", "Systematic process of identifying and resolving network problems"),
        ("Trust Boundary", "Network point where QoS markings are applied or re-marked"),
        ("Tunnel", "Encapsulation of one protocol inside another for transport across incompatible network"),
        ("Two-Factor Authentication", "2FA – requiring two forms of verification (something you know + something you have)"),
        ("Unicast", "One-to-one packet delivery from single source to single destination"),
        ("URL", "Uniform Resource Locator – address for web resources (https://www.example.com/path)"),
        ("VLAN Hopping", "Attack allowing attacker on one VLAN to access another VLAN (via switch spoofing or DTP)"),
        ("VMware", "Virtualization platform for running multiple OSes on physical servers; often used in home labs"),
        ("VoIP", "Voice over IP – transmitting voice calls as data packets using protocols like SIP and RTP"),
        ("VXLAN", "Virtual Extensible LAN – overlay network using UDP encapsulation; scales beyond 4094 VLANs"),
        ("WAN Interface Card", "WIC – modular hardware card providing WAN connectivity to Cisco routers"),
        ("WAP", "Wireless Access Point – Wi-Fi device providing network connectivity to wireless clients"),
        ("Warm Standby", "Backup system powered on and updated but not active; faster failover than cold standby"),
        ("Wildcard Mask", "Inverted subnet mask used in OSPF/EIGRP network statements and ACLs"),
        ("Wireshark", "Open-source packet capture and analysis tool; widely used for network troubleshooting"),
        ("Worm", "Self-replicating malware that spreads across networks without user interaction"),
        ("XMPP", "Extensible Messaging and Presence Protocol – used in real-time messaging applications"),
        ("Yagi Antenna", "Directional antenna with high gain; used for point-to-point wireless links"),
        ("Zero Trust", "Security model assuming no implicit trust; every access request is verified regardless of location"),
        ("Zigbee", "Low-power wireless protocol (IEEE 802.15.4) for IoT mesh networks"),
        ("Zone-Based Firewall", "Cisco IOS firewall model assigning interfaces to security zones with inter-zone policies"),
    ]

    terms_sorted = sorted(terms, key=lambda x: x[0].upper())
    make_table(doc, ["Term", "Definition"], [(t, d) for t, d in terms_sorted])
    pb(doc)

def appendix_c(doc):
    add_h1_raw(doc, "Appendix C: Recommended Resources")
    add_h2_raw(doc, "Official Study Guides and Books")
    bullet(doc, "CompTIA Network+ Study Guide by Mike Meyers (McGraw-Hill) – comprehensive and accessible")
    bullet(doc, "CompTIA Network+ Cert Guide by Anthony Sequeira (Pearson) – official study guide format")
    bullet(doc, "CCNA 200-301 Official Cert Guide (2 vols.) by Wendell Odom (Cisco Press) – the definitive CCNA reference")
    bullet(doc, "31 Days Before Your CCNA Exam by Scott Bennett (Cisco Press) – quick review")
    bullet(doc, "Networking All-in-One For Dummies by Doug Lowe – accessible introduction")

    add_h2_raw(doc, "Online Learning Platforms")
    bullet(doc, "Cisco NetAcad (netacad.com) – free courses: Introduction to Networks, SRWE, ENSA, free Packet Tracer")
    bullet(doc, "CBT Nuggets (cbtnuggets.com) – high-quality video training for Network+ and CCNA")
    bullet(doc, "Udemy – Search for 'CCNA 200-301' by David Bombal or 'CompTIA Network+' by Mike Meyers")
    bullet(doc, "LinkedIn Learning – Networking fundamentals and certification prep courses")
    bullet(doc, "Pluralsight – Enterprise networking courses and labs")
    bullet(doc, "Cisco DevNet (developer.cisco.com) – automation, APIs, and programmability sandboxes")

    add_h2_raw(doc, "YouTube Channels")
    bullet(doc, "David Bombal – Deep-dive CCNA labs, Python automation, network fundamentals")
    bullet(doc, "NetworkChuck – Engaging, fun networking videos; great for beginners; CCNA content")
    bullet(doc, "Jeremy's IT Lab (Jeremy Cioara) – Free CCNA 200-301 complete course on YouTube")
    bullet(doc, "Professor Messer – Free CompTIA Network+ and other CompTIA study resources")
    bullet(doc, "Keith Barker (CBT Nuggets) – Expert CCNP and CCNA content")
    bullet(doc, "Eli the Computer Guy – Broad IT and networking topics")
    bullet(doc, "Practical Networking (pracnet.net) – Subnetting and routing deep dives")

    add_h2_raw(doc, "Practice Exam Sites")
    bullet(doc, "Boson ExSim-Max – Industry-leading practice exams; most realistic simulation questions")
    bullet(doc, "MeasureUp – Official CompTIA and Cisco practice tests")
    bullet(doc, "CertMaster Practice (CompTIA) – Official CompTIA adaptive practice engine")
    bullet(doc, "Cisco Learning Network – Free practice quizzes and study materials (learningnetwork.cisco.com)")
    bullet(doc, "Whizlabs – Affordable practice tests for Network+ and CCNA")
    bullet(doc, "ExamTopics – Community-submitted exam questions (verify accuracy)")

    add_h2_raw(doc, "Lab and Simulation Tools")
    bullet(doc, "Cisco Packet Tracer (free via NetAcad) – Primary lab tool for this tutorial")
    bullet(doc, "GNS3 (gns3.com, open source) – Real IOS image emulation; advanced labs")
    bullet(doc, "EVE-NG (eve-ng.net) – Professional network emulation platform")
    bullet(doc, "Cisco VIRL / CML (Cisco Modeling Labs) – Commercial version with official images")
    bullet(doc, "Cisco DevNet Sandboxes (free) – Access to real Cisco devices via cloud API")

    add_h2_raw(doc, "Websites and Reference Tools")
    bullet(doc, "subnet.tips – Online subnet calculator")
    bullet(doc, "vlsm-calc.net – VLSM design calculator")
    bullet(doc, "rfcreader.com – Easy-to-read RFC reference")
    bullet(doc, "wireshark.org – Free packet capture and analysis tool")
    bullet(doc, "ipvs.com / ping.tools – Internet connectivity testing tools")
    pb(doc)

def appendix_d(doc):
    add_h1_raw(doc, "Appendix D: Career Path Guidance")
    body(doc, "Networking certifications provide a structured, recognized progression path from entry-level to expert. Below is the recommended progression for networking professionals.")

    add_h2_raw(doc, "Certification Roadmap")
    make_table(doc,
        ["Stage", "Certification", "Vendor", "Prerequisites", "Estimated Study Time"],
        [
            ["Entry", "CompTIA Network+", "CompTIA", "CompTIA A+ recommended", "3-6 months"],
            ["Entry", "Cisco CCNA 200-301", "Cisco", "No formal requirement", "4-8 months"],
            ["Associate", "CompTIA Security+", "CompTIA", "Network+ recommended", "2-4 months after Net+"],
            ["Associate", "Cisco CCNP Enterprise", "Cisco", "CCNA recommended", "6-12 months after CCNA"],
            ["Professional", "Cisco CCNP Security", "Cisco", "CCNA Security or equivalent", "6-12 months"],
            ["Professional", "CompTIA CASP+", "CompTIA", "Security+, 5yr experience", "6-12 months"],
            ["Expert", "Cisco CCIE Enterprise", "Cisco", "Years of experience; no formal prereq", "1-3 years"],
            ["Expert", "Cisco CCIE Security", "Cisco", "Expert-level security experience", "1-3 years"],
            ["Specialist", "AWS/Azure/GCP Networking", "Cloud vendors", "CCNA recommended baseline", "3-6 months each"],
            ["Specialist", "Cisco DevNet Associate", "Cisco", "Programming + networking knowledge", "3-6 months"],
        ]
    )

    add_h2_raw(doc, "Common Job Roles and Typical Salaries (US Market)")
    make_table(doc,
        ["Role", "Typical Certs", "US Median Salary", "Description"],
        [
            ["Help Desk/Desktop Support", "A+, Net+", "$40,000–$55,000", "First-line IT support"],
            ["Network Technician", "Network+", "$50,000–$65,000", "Cable installation, basic switch config"],
            ["Junior Network Engineer", "CCNA", "$60,000–$80,000", "Router/switch config, VLAN, troubleshooting"],
            ["Network Engineer", "CCNA/CCNP", "$80,000–$110,000", "Enterprise design, routing protocols, security"],
            ["Senior Network Engineer", "CCNP+", "$100,000–$140,000", "Architecture, automation, mentor junior staff"],
            ["Network Architect", "CCIE or equivalent", "$130,000–$170,000+", "Strategic design, business alignment"],
            ["Network Security Engineer", "CCNA Sec / CCNP Sec", "$90,000–$130,000", "Firewall, IPS, zero-trust implementation"],
            ["Cloud Network Engineer", "AWS/Azure + CCNA", "$110,000–$150,000", "SD-WAN, cloud networking, DevNetOps"],
            ["NOC Engineer", "CCNA/Net+", "$55,000–$80,000", "24/7 monitoring, incident response"],
            ["Network Automation Engineer", "DevNet + CCNP", "$110,000–$145,000", "Python, Ansible, CI/CD for networks"],
        ]
    )

    add_h2_raw(doc, "Career Development Tips")
    numbered(doc, "Get your CCNA first – it is broadly recognized and opens doors across the industry. Pair it with Network+ for vendor-neutral credibility.")
    numbered(doc, "Build a home lab – Even 2-3 old Cisco routers and switches from eBay (~$50-100 total) provide invaluable hands-on experience that no simulator fully replicates.")
    numbered(doc, "Contribute to the community – Write blog posts, answer questions on Reddit (r/ccna, r/networking), and share your labs on GitHub. This builds your professional reputation.")
    numbered(doc, "Get real-world experience – Internships, volunteer IT work for non-profits, or home lab projects give you stories to tell in interviews. Certifications open doors; experience keeps them open.")
    numbered(doc, "Learn Python basics – Even basic scripting (Netmiko, requests library) significantly differentiates you in the job market. Automation skills command 20-30% salary premiums.")
    numbered(doc, "Stay current – Networking evolves rapidly. Subscribe to Cisco's blog, attend Cisco Live (often has free virtual attendance), and follow industry thought leaders on LinkedIn.")
    numbered(doc, "Network (the human kind too) – Join your local ISOC chapter, attend Cisco User Group meetings, and connect with professionals on LinkedIn. Many jobs are filled through referrals.")
    numbered(doc, "Document everything – Maintain a lab notebook (digital or physical), document your configurations, and build a GitHub portfolio of your automation scripts and network designs.")

    callout(doc, 'tip', 'First Job Advice', "When interviewing for your first networking role, bring your Packet Tracer or GNS3 lab screenshots. Offer to explain a topology you built. Demonstrating practical, hands-on knowledge from Day 1 sets you apart from candidates who only studied theory. Employers want engineers who can do, not just describe.")
    pb(doc)

# ── Main Execution ────────────────────────────────────────────

def main():
    doc = Document()
    setup_document(doc)
    setup_footer(doc)

    print("Creating cover page...")
    cover_page(doc)
    print("Creating TOC...")
    toc_section(doc)
    print("Creating How to Use...")
    how_to_use(doc)
    print("Writing Chapter 1...")
    chapter1(doc)
    print("Writing Chapter 2...")
    chapter2(doc)
    print("Writing Chapter 3...")
    chapter3(doc)
    print("Writing Chapter 4...")
    chapter4(doc)
    print("Writing Chapter 5...")
    chapter5(doc)
    print("Writing Chapter 6...")
    chapter6(doc)
    print("Writing Chapter 7...")
    chapter7(doc)
    print("Writing Chapter 8...")
    chapter8(doc)
    print("Writing Chapter 9...")
    chapter9(doc)
    print("Writing Chapter 10...")
    chapter10(doc)
    print("Writing Chapter 11 (15 labs)...")
    chapter11(doc)
    print("Writing Chapter 12 (100 questions)...")
    chapter12(doc)
    print("Writing Appendix A...")
    appendix_a(doc)
    print("Writing Appendix B (Glossary)...")
    appendix_b(doc)
    print("Writing Appendix C...")
    appendix_c(doc)
    print("Writing Appendix D...")
    appendix_d(doc)

    print(f"Saving document to {OUTPUT_PATH} ...")
    doc.save(OUTPUT_PATH)
    print(f"Done! File saved: {OUTPUT_PATH}")

if __name__ == "__main__":
    main()
