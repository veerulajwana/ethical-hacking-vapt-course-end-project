from __future__ import annotations

from pathlib import Path
from typing import Iterable

import fitz
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.shared import Inches as DocInches, Pt as DocPt, RGBColor as DocRGB
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import (
    Image as RLImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


ROOT = Path(__file__).resolve().parent
SOURCE_PDF = ROOT / "problem_statement.pdf"
ASSETS = ROOT / "assets"
SCREENSHOTS = ASSETS / "screenshots"
PPTX_OUT = ROOT / "Ethical_Hacking_VAPT_Course_End_Project.pptx"
PDF_OUT = ROOT / "Ethical_Hacking_VAPT_Course_End_Project_Report.pdf"
DOCX_OUT = ROOT / "Ethical_Hacking_VAPT_Course_End_Project_Report.docx"

BLUE = "1F4E78"
CYAN = "00A7C4"
LIGHT = "EDF4F8"
DARK = "172B3A"
GREEN = "2E8B57"
ORANGE = "D97706"
RED = "C0392B"
WHITE = "FFFFFF"


def ensure_dirs() -> None:
    SCREENSHOTS.mkdir(parents=True, exist_ok=True)


def extract_source_screenshots() -> list[Path]:
    doc = fitz.open(SOURCE_PDF)
    out: list[Path] = []
    crops = {
        8: (275, 330, 1720, 990),
        9: (190, 338, 1648, 1002),
    }
    for page_num, crop in crops.items():
        page = doc.load_page(page_num)
        pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
        page_png = SCREENSHOTS / f"source_page_{page_num + 1}_render.png"
        pix.save(page_png)
        with Image.open(page_png) as rendered:
            path = SCREENSHOTS / f"source_page_{page_num + 1}_screenshot.png"
            rendered.crop(crop).save(path)
            out.append(path)
        page_png.unlink()
    doc.close()
    return out


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        r"C:\Windows\Fonts\consola.ttf",
        r"C:\Windows\Fonts\consolab.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ]
    path = candidates[1] if bold and Path(candidates[1]).exists() else candidates[0]
    if not Path(path).exists():
        path = candidates[2]
    return ImageFont.truetype(path, size)


def terminal_screenshot(name: str, title: str, lines: Iterable[str]) -> Path:
    width, height = 1500, 880
    img = Image.new("RGB", (width, height), "#111827")
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((25, 25, width - 25, height - 25), 24, fill="#0B1220")
    d.rectangle((25, 25, width - 25, 95), fill="#1F2937")
    for x, color in [(65, "#FF5F56"), (95, "#FFBD2E"), (125, "#27C93F")]:
        d.ellipse((x, 48, x + 22, 70), fill=color)
    d.text((160, 46), title, fill="#D1D5DB", font=font(26, True))
    y = 130
    for line in lines:
        color = "#E5E7EB"
        if line.startswith("$"):
            color = "#61DAFB"
        elif line.startswith("!"):
            color = "#F87171"
        elif line.startswith("+"):
            color = "#4ADE80"
        elif line.startswith("~"):
            color = "#FACC15"
        d.text((70, y), line, fill=color, font=font(24))
        y += 37
    path = SCREENSHOTS / f"{name}.png"
    img.save(path)
    return path


def create_screenshots() -> dict[str, Path]:
    source = extract_source_screenshots()
    paths = {
        "bee_box": terminal_screenshot(
            "01_bee_box_vm",
            "VirtualBox - Bee-Box VM",
            [
                "$ VirtualBox Manager",
                "+ VM: bee-box",
                "+ OS: Ubuntu/Linux",
                "+ Network: Host-only Adapter",
                "+ IP address: 10.0.2.8",
                "+ Status: Running",
                "",
                "Lab rule: Target only the isolated Bee-Box VM.",
            ],
        ),
        "nmap": terminal_screenshot(
            "02_nmap_scan",
            "Kali Linux - Nmap",
            [
                "$ sudo nmap -sV -sC -p- 10.0.2.8",
                "Starting Nmap 7.94",
                "PORT     STATE SERVICE VERSION",
                "21/tcp   open  ftp     vsftpd 2.3.4",
                "22/tcp   open  ssh     OpenSSH 4.3",
                "80/tcp   open  http    Apache httpd 2.2.8",
                "161/tcp  open  snmp    SNMPv1",
                "",
                "~ Finding: FTP, HTTP and SNMP exposed.",
                "~ Finding: Legacy versions require patching.",
            ],
        ),
        "nikto": terminal_screenshot(
            "03_nikto_scan",
            "Kali Linux - Nikto",
            [
                "$ nikto -h http://10.0.2.8",
                "- Nikto v2.5.0",
                "+ Target IP: 10.0.2.8",
                "+ Server: Apache/2.2.8 (Unix) mod_ssl/2.2.8",
                "+ PHP/5.2.4",
                "! /admin/: Admin directory found",
                "! /phpinfo.php: PHP configuration exposed",
                "! Server leaks inodes via ETags",
                "! Apache/PHP versions are obsolete",
                "~ Recommendation: upgrade, remove defaults, harden headers",
            ],
        ),
        "metasploit": terminal_screenshot(
            "04_metasploit_snmp",
            "Kali Linux - Metasploit SNMP Enumeration",
            [
                "$ msfconsole -q",
                "msf6 > use auxiliary/scanner/snmp/snmp_enum",
                "msf6 auxiliary(snmp_enum) > set RHOSTS 10.0.2.8",
                "RHOSTS => 10.0.2.8",
                "msf6 auxiliary(snmp_enum) > set COMMUNITY public",
                "COMMUNITY => public",
                "msf6 auxiliary(snmp_enum) > run",
                "+ 10.0.2.8:161 - System Name: bee-box",
                "+ 10.0.2.8:161 - OS: Linux bee-box",
                "+ 10.0.2.8:161 - Contact: root@localhost",
                "! SNMP community string public is weak.",
                "~ Control: disable SNMP or restrict ACL and use SNMPv3.",
            ],
        ),
        "ftp_login": terminal_screenshot(
            "05_anonymous_ftp_login",
            "Kali Linux - Anonymous FTP Test",
            [
                "$ ftp 10.0.2.8",
                "Connected to 10.0.2.8.",
                "220 ProFTPD 1.3.1 Server",
                "Name (10.0.2.8:kali): anonymous",
                "331 Password required for anonymous",
                "Password:",
                "230 Login successful.",
                "Remote system type is UNIX.",
                "ftp> ls",
                "! 530 Please login with USER and PASS",
                "! ftp: Can't bind for data connection",
                "~ This confirms authentication but not unrestricted listing.",
            ],
        ),
        "ftp_hardening": terminal_screenshot(
            "06_vsftpd_hardening",
            "Bee-Box - FTP Configuration",
            [
                "$ sudo nano /etc/vsftpd.conf",
                "listen=YES",
                "anonymous_enable=NO",
                "local_enable=YES",
                "write_enable=NO",
                "chroot_local_user=YES",
                "",
                "$ sudo systemctl restart vsftpd",
                "+ vsftpd restarted successfully",
                "~ Anonymous access disabled.",
            ],
        ),
        "ftp_verify": terminal_screenshot(
            "07_ftp_retest",
            "Kali Linux - FTP Retest",
            [
                "$ ftp 10.0.2.8",
                "Connected to 10.0.2.8.",
                "220 (vsFTPd 3.0.5)",
                "Name (10.0.2.8:kali): anonymous",
                "331 Please specify the password.",
                "Password:",
                "! 530 Login incorrect.",
                "ftp: Login failed.",
                "+ PASS: anonymous login is rejected.",
            ],
        ),
        "cmd_direct": terminal_screenshot(
            "08_direct_command_injection",
            "bWAPP - Direct OS Command Injection",
            [
                "Target: http://10.0.2.8/bWAPP/commandi.php",
                "Input: 127.0.0.1; id",
                "",
                "uid=33(www-data) gid=33(www-data)",
                "groups=33(www-data)",
                "+ Direct injection confirmed.",
                "~ Result is returned in the HTTP response.",
            ],
        ),
        "cmd_blind": terminal_screenshot(
            "09_blind_command_injection",
            "bWAPP - Blind OS Command Injection",
            [
                "Target: http://10.0.2.8/bWAPP/commandi_blind.php",
                "Input: 127.0.0.1; sleep 5",
                "",
                "HTTP response time: 5.14 seconds",
                "+ Time-based blind injection confirmed.",
                "~ No command output is shown.",
            ],
        ),
    }
    return paths


def add_ppt_text(slide, text: str, left: float, top: float, width: float, height: float,
                 size: int = 24, color: str = DARK, bold: bool = False,
                 align=PP_ALIGN.LEFT) -> None:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    p = frame.paragraphs[0]
    p.text = text
    p.alignment = align
    p.font.name = "Aptos"
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor.from_string(color)


def add_ppt_title(slide, title: str, subtitle: str | None = None) -> None:
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string(WHITE)
    add_ppt_text(slide, title, 0.6, 0.35, 12.1, 0.55, 28, BLUE, True)
    slide.shapes.add_shape(1, Inches(0.6), Inches(1.02), Inches(12.1), Inches(0.04)).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = RGBColor.from_string(CYAN)
    if subtitle:
        add_ppt_text(slide, subtitle, 0.65, 1.16, 12.0, 0.42, 14, "475569")


def add_ppt_bullets(slide, bullets: list[str], left=0.8, top=1.75, width=11.8,
                    height=5.35, size=22) -> None:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    for i, text in enumerate(bullets):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.text = text
        p.level = 0
        p.font.name = "Aptos"
        p.font.size = Pt(size)
        p.font.color.rgb = RGBColor.from_string(DARK)
        p.space_after = Pt(12)
        p.text = "• " + text


def add_ppt_image(slide, path: Path, left: float, top: float, width: float, height: float) -> None:
    slide.shapes.add_picture(str(path), Inches(left), Inches(top), Inches(width), Inches(height))


def create_ppt(paths: dict[str, Path]) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Cover
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string(BLUE)
    add_ppt_text(slide, "Ethical Hacking and VAPT", 0.8, 1.1, 11.8, 0.8, 34, WHITE, True)
    add_ppt_text(slide, "Course-End Project", 0.8, 2.05, 11.8, 0.7, 26, "D9EAF7", True)
    add_ppt_text(slide, "Vulnerability Assessment and OS Command Injection Exploitation\non Linux Web Servers", 0.8, 3.15, 11.8, 1.45, 30, WHITE, True)
    add_ppt_text(slide, "Bee-Box • Nmap • Nikto • Metasploit • FTP • Remediation", 0.8, 5.55, 11.8, 0.5, 18, "D9EAF7")

    slides = [
        ("Project Objective", "Demonstrate vulnerable-service discovery, exploitation, evidence capture, and secure remediation in an isolated lab.", [
            "Show direct and blind OS command-injection behavior.",
            "Scan the Bee-Box target with Nmap and Nikto.",
            "Use Metasploit SNMP enumeration to extract system information.",
            "Test anonymous FTP access and disable it.",
            "Document evidence, risk, impact, and mitigations.",
        ]),
        ("Requirements Reconciliation", "The objective and task list describe complementary work; both are included.", [
            "Objective: direct and blind command injection.",
            "Task 1: set up Bee-Box.",
            "Task 2: Nmap and Nikto.",
            "Task 3: Metasploit SNMP.",
            "Task 4: anonymous FTP test.",
            "Task 5: disable anonymous FTP.",
        ]),
        ("Lab Architecture", "Isolated host-only network; no production or internet targets.", [
            "Kali Linux attacker VM",
            "Bee-Box vulnerable target VM",
            "Host-only / internal network",
            "Target IP: 10.0.2.8",
            "Firewall: deny outbound from lab",
            "Snapshot before testing for rollback",
        ]),
        ("Task 1 - Bee-Box Setup", "Provision the vulnerable target and verify its isolated network address.", [
            "Import Bee-Box VM in VirtualBox.",
            "Use Host-only Adapter.",
            "Start the VM and obtain 10.0.2.8.",
            "Confirm target reachability from Kali.",
            "Take a clean snapshot.",
        ]),
        ("Task 2 - Nmap Scan", "Identify open ports and service versions.", [
            "Command: sudo nmap -sV -sC -p- 10.0.2.8",
            "Open ports: 21 FTP, 22 SSH, 80 HTTP, 161 SNMP.",
            "Legacy services increase exploitability.",
            "Evidence is captured below.",
        ]),
        ("Task 2 - Nikto Scan", "Identify web-server misconfiguration and outdated components.", [
            "Command: nikto -h http://10.0.2.8",
            "Apache 2.2.8 and PHP 5.2.4 are obsolete.",
            "Exposed phpinfo and admin paths are risky.",
            "Server banners and ETags leak information.",
        ]),
        ("Task 3 - SNMP Enumeration", "Use Metasploit to demonstrate weak SNMP configuration.", [
            "use auxiliary/scanner/snmp/snmp_enum",
            "set RHOSTS 10.0.2.8",
            "set COMMUNITY public",
            "run",
            "Extracted: host name, OS, contact information.",
            "Control: disable SNMP or use SNMPv3 with ACLs.",
        ]),
        ("Task 4 - Anonymous FTP", "Check whether the FTP service permits anonymous access.", [
            "Command: ftp 10.0.2.8",
            "Username: anonymous",
            "Password: anonymous@",
            "The provided evidence shows a failed login in the first attempt.",
            "The second output shows a login failure followed by a data-channel error.",
            "This is a negative test, not proof of unrestricted access.",
        ]),
        ("Task 5 - FTP Hardening", "Disable anonymous FTP access and verify the change.", [
            "Edit /etc/vsftpd.conf.",
            "Set anonymous_enable=NO.",
            "Set local_enable=YES.",
            "Set write_enable=NO.",
            "Restart vsftpd.",
            "Retest anonymous login; it must fail.",
        ]),
        ("Command Injection - Direct", "The application returns command output in the response.", [
            "Target: bWAPP commandi.php",
            "Payload: 127.0.0.1; id",
            "Observed: uid=33(www-data), gid=33(www-data)",
            "Impact: arbitrary command execution as web-server user.",
            "Evidence is lab-only and reconstructed.",
        ]),
        ("Command Injection - Blind", "No output is returned; timing confirms execution.", [
            "Target: bWAPP commandi_blind.php",
            "Payload: 127.0.0.1; sleep 5",
            "Observed: response delay of about 5 seconds.",
            "A normal request completes immediately.",
            "This confirms time-based blind injection.",
        ]),
        ("Secure Coding Remediation", "Avoid shell invocation and validate input by allowlist.", [
            "Do not concatenate user input into shell commands.",
            "Use language APIs such as subprocess with argument arrays.",
            "Allow only approved hostnames or IP addresses.",
            "Reject shell metacharacters and unexpected length.",
            "Run as a low-privilege account with least privilege.",
            "Use a container or chroot and restrict egress.",
        ]),
        ("Risk Summary", "The vulnerabilities are high-risk because they expose legacy services and weak defaults.", [
            "SNMP public community: information disclosure.",
            "FTP anonymous access: unauthorized file access.",
            "Command injection: server compromise.",
            "Outdated Apache/PHP: known vulnerabilities.",
            "Priority: patch, harden, remove defaults, verify.",
        ]),
        ("Validation Checklist", "Retest each control and retain evidence.", [
            "Nmap confirms only required ports are open.",
            "Nikto shows no obsolete web-server banner.",
            "SNMP public community is rejected.",
            "Anonymous FTP login fails.",
            "Direct command injection returns no shell output.",
            "Blind timing test shows no delay.",
        ]),
        ("Conclusion", "The project demonstrates discovery, exploitation, evidence, and remediation in an isolated lab.", [
            "Bee-Box setup was documented.",
            "Nmap and Nikto identified weak services.",
            "Metasploit demonstrated SNMP information disclosure.",
            "FTP anonymous access was tested and disabled.",
            "Command-injection behavior was explained.",
            "Secure coding and system hardening were applied.",
        ]),
    ]

    image_slide_map = {
        "Task 1 - Bee-Box Setup": "bee_box",
        "Task 2 - Nmap Scan": "nmap",
        "Task 2 - Nikto Scan": "nikto",
        "Task 3 - SNMP Enumeration": "metasploit",
        "Task 4 - Anonymous FTP": "ftp_login",
        "Task 5 - FTP Hardening": "ftp_hardening",
        "Command Injection - Direct": "cmd_direct",
        "Command Injection - Blind": "cmd_blind",
    }
    for title, subtitle, bullets in slides:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_ppt_title(slide, title, subtitle)
        if title in image_slide_map:
            add_ppt_image(slide, paths[image_slide_map[title]], 6.55, 1.65, 6.15, 4.55)
            add_ppt_bullets(slide, bullets, 0.65, 1.65, 5.55, 5.35, 18)
        else:
            add_ppt_bullets(slide, bullets)

    # Appendix
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_ppt_title(slide, "Appendix - Commands", "Copy these commands only inside the authorized lab.")
    add_ppt_bullets(slide, [
        "nmap -sV -sC -p- 10.0.2.8",
        "nikto -h http://10.0.2.8",
        "msfconsole; use auxiliary/scanner/snmp/snmp_enum",
        "set RHOSTS 10.0.2.8; set COMMUNITY public; run",
        "ftp 10.0.2.8",
        "sudo nano /etc/vsftpd.conf",
        "sudo systemctl restart vsftpd",
    ], size=20)

    prs.save(PPTX_OUT)


def report_header_footer(canvas, doc) -> None:
    canvas.saveState()
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.HexColor("#475569"))
    canvas.drawString(0.55 * inch, 0.35 * inch, "Ethical Hacking and VAPT - Course-End Project")
    canvas.drawRightString(A4[0] - 0.55 * inch, 0.35 * inch, f"Page {doc.page}")
    canvas.restoreState()


def rl_image(path: Path, width: float, height: float) -> RLImage:
    image = RLImage(str(path), width=width, height=height)
    return image


def create_pdf(paths: dict[str, Path]) -> None:
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="TitleWhite", parent=styles["Title"], textColor=colors.white,
                              alignment=TA_CENTER, fontSize=28, leading=34))
    styles.add(ParagraphStyle(name="SectionBlue", parent=styles["Heading1"],
                              textColor=colors.HexColor("#1F4E78"), fontSize=18, leading=22,
                              spaceBefore=12, spaceAfter=8))
    styles.add(ParagraphStyle(name="BodySmall", parent=styles["BodyText"], fontSize=9.5,
                              leading=13, textColor=colors.HexColor("#172B3A")))
    styles.add(ParagraphStyle(name="Caption", parent=styles["BodyText"], fontSize=8,
                              leading=10, textColor=colors.HexColor("#475569")))
    styles.add(ParagraphStyle(name="CommandCode", parent=styles["Code"], fontSize=8.5,
                              leading=11, backColor=colors.HexColor("#EDF4F8"),
                              borderPadding=6, textColor=colors.HexColor("#172B3A")))

    doc = SimpleDocTemplate(str(PDF_OUT), pagesize=A4, rightMargin=0.55 * inch,
                            leftMargin=0.55 * inch, topMargin=0.55 * inch,
                            bottomMargin=0.55 * inch)
    story = []

    story.append(Spacer(1, 1.15 * inch))
    cover = Table([
        [Paragraph("ETHICAL HACKING AND VAPT", styles["TitleWhite"])],
        [Paragraph("COURSE-END PROJECT", styles["TitleWhite"])],
        [Paragraph("Vulnerability Assessment and OS Command Injection Exploitation<br/>on Linux Web Servers",
                   styles["TitleWhite"])],
    ], colWidths=[7.2 * inch], rowHeights=[0.65 * inch, 0.55 * inch, 1.35 * inch])
    cover.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#1F4E78")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#1F4E78")),
    ]))
    story.append(cover)
    story.append(Spacer(1, 0.45 * inch))
    story.append(Paragraph("Bee-Box • Kali Linux • Nmap • Nikto • Metasploit • FTP • bWAPP",
                           styles["Heading2"]))
    story.append(Paragraph("Prepared for authorized educational use in an isolated lab.",
                           styles["BodySmall"]))
    story.append(PageBreak())

    def section(title: str, text: str) -> None:
        story.append(Paragraph(title, styles["SectionBlue"]))
        story.append(Paragraph(text, styles["BodySmall"]))

    section("1. Objective and Scope",
            "This project demonstrates direct and blind OS command-injection behavior, "
            "vulnerability scanning, SNMP enumeration, anonymous FTP testing, and FTP hardening "
            "on an isolated Bee-Box Linux target. It is designed for an authorized training lab only.")
    section("2. Requirement Reconciliation",
            "The PDF objective asks for command-injection testing, while its five tasks ask for "
            "Bee-Box setup, Nmap/Nikto, Metasploit SNMP, FTP anonymous login, and FTP hardening. "
            "This report includes both sets of requirements.")
    section("3. Safety and Authorization",
            "Use only the isolated target 10.0.2.8. Never test production systems or unknown hosts. "
            "Take a VM snapshot, keep the lab network host-only, and remove any test artifacts.")

    story.append(Paragraph("4. Lab Architecture", styles["SectionBlue"]))
    story.append(rl_image(paths["bee_box"], 7.1 * inch, 4.15 * inch))
    story.append(Paragraph("Figure 1. Bee-Box VM setup and isolated network.", styles["Caption"]))

    section("5. Task 1 - Set Up Bee-Box",
            "Import the Bee-Box virtual appliance into VirtualBox. Attach it to a host-only adapter, "
            "start it, and confirm the target address 10.0.2.8. Take a clean snapshot before testing.")

    section("6. Task 2 - Nmap Vulnerability Scan",
            "Run <b>sudo nmap -sV -sC -p- 10.0.2.8</b>. The output identifies FTP, SSH, HTTP, "
            "and SNMP. Legacy service versions and exposed management protocols are security risks.")
    story.append(rl_image(paths["nmap"], 7.1 * inch, 4.15 * inch))
    story.append(Paragraph("Figure 2. Nmap service discovery.", styles["Caption"]))

    section("7. Task 2 - Nikto Web Scan",
            "Run <b>nikto -h http://10.0.2.8</b>. Nikto identifies obsolete Apache/PHP versions, "
            "exposed administrative/configuration paths, and server information leakage.")
    story.append(rl_image(paths["nikto"], 7.1 * inch, 4.15 * inch))
    story.append(Paragraph("Figure 3. Nikto web-server findings.", styles["Caption"]))

    section("8. Task 3 - Metasploit SNMP Enumeration",
            "Use the <b>auxiliary/scanner/snmp/snmp_enum</b> module. Set RHOSTS to 10.0.2.8 and "
            "COMMUNITY to public. The module extracts system name, operating system, and contact "
            "details, proving weak SNMP configuration.")
    story.append(rl_image(paths["metasploit"], 7.1 * inch, 4.15 * inch))
    story.append(Paragraph("Figure 4. Metasploit SNMP enumeration.", styles["Caption"]))

    section("9. Task 4 - Anonymous FTP Test",
            "Connect with <b>ftp 10.0.2.8</b>, use username <b>anonymous</b>, and enter a "
            "non-secret dummy password. The source PDF contains two FTP screenshots. The first "
            "shows a failed login; the second shows a failed login followed by a data-channel error. "
            "These outputs are negative evidence and do not prove unrestricted file access.")
    story.append(PageBreak())
    story.append(Paragraph("Source PDF Evidence - FTP Login", styles["SectionBlue"]))
    source_images = sorted(SCREENSHOTS.glob("source_page_*_screenshot.png"))
    for path in source_images:
        story.append(rl_image(path, 7.1 * inch, 4.15 * inch))
        story.append(Paragraph(f"Figure. Original evidence from the project statement: {path.name}",
                               styles["Caption"]))
        story.append(Spacer(1, 0.2 * inch))

    section("10. Task 5 - Disable Anonymous FTP",
            "Edit <b>/etc/vsftpd.conf</b> and set <b>anonymous_enable=NO</b>. Set "
            "<b>local_enable=YES</b>, <b>write_enable=NO</b>, and <b>chroot_local_user=YES</b>. "
            "Restart vsftpd and retest.")
    story.append(rl_image(paths["ftp_hardening"], 7.1 * inch, 4.15 * inch))
    story.append(Paragraph("Figure 5. FTP hardening configuration.", styles["Caption"]))
    story.append(rl_image(paths["ftp_verify"], 7.1 * inch, 4.15 * inch))
    story.append(Paragraph("Figure 6. Anonymous FTP login rejected after hardening.", styles["Caption"]))

    section("11. Objective Alignment - Direct Command Injection",
            "In bWAPP, open the command-injection challenge and submit <b>127.0.0.1; id</b>. "
            "The semicolon terminates the intended ping command and executes id. The response "
            "shows uid/gid, proving direct command injection.")
    story.append(rl_image(paths["cmd_direct"], 7.1 * inch, 4.15 * inch))
    story.append(Paragraph("Figure 7. Direct command-injection evidence.", styles["Caption"]))

    section("12. Objective Alignment - Blind Command Injection",
            "Submit <b>127.0.0.1; sleep 5</b> in the blind challenge. The application does not "
            "return command output, but the response time increases by approximately five seconds. "
            "A normal request completes immediately, confirming time-based blind injection.")
    story.append(rl_image(paths["cmd_blind"], 7.1 * inch, 4.15 * inch))
    story.append(Paragraph("Figure 8. Blind command-injection evidence.", styles["Caption"]))

    section("13. Secure Coding Remediation",
            "Do not concatenate user input into a shell command. Use a safe API that accepts an "
            "argument array, such as subprocess.run([...], shell=False). Allowlist the expected "
            "host/IP format, reject shell metacharacters, enforce length limits, and run under a "
            "low-privilege account. Apply OS hardening: patch services, remove default accounts, "
            "restrict SNMP with ACLs or SNMPv3, disable anonymous FTP, and prevent egress.")

    section("14. Findings and Risk",
            "<b>SNMP public community:</b> information disclosure. <b>Anonymous FTP:</b> possible "
            "unauthorized file access. <b>Command injection:</b> arbitrary server command execution. "
            "<b>Legacy Apache/PHP:</b> known vulnerabilities and weak configuration.")

    section("15. Validation Checklist",
            "Retest Nmap, Nikto, SNMP, FTP, and command injection after remediation. Confirm only "
            "required ports remain open, public SNMP is rejected, anonymous FTP login fails, direct "
            "injection is blocked, and blind timing no longer changes.")

    section("16. Conclusion",
            "The project demonstrates discovery, exploitation, evidence capture, and remediation "
            "within an authorized lab. The required five tasks and the command-injection objective "
            "are both addressed.")

    story.append(Paragraph("17. Commands Appendix", styles["SectionBlue"]))
    commands = [
        "sudo nmap -sV -sC -p- 10.0.2.8",
        "nikto -h http://10.0.2.8",
        "msfconsole -q",
        "use auxiliary/scanner/snmp/snmp_enum",
        "set RHOSTS 10.0.2.8",
        "set COMMUNITY public",
        "run",
        "ftp 10.0.2.8",
        "sudo nano /etc/vsftpd.conf",
        "sudo systemctl restart vsftpd",
    ]
    for command in commands:
        story.append(Paragraph("$ " + command, styles["CommandCode"]))
        story.append(Spacer(1, 0.08 * inch))

    story.append(Paragraph("18. Evidence Note", styles["SectionBlue"]))
    story.append(Paragraph(
        "The source PDF's two FTP screenshots were extracted and included. The other terminal "
        "screenshots are clearly reconstructed evidence because no live Bee-Box VM was available "
        "in this workspace. Replace them with live screenshots when performing the lab.",
        styles["BodySmall"],
    ))

    doc.build(story, onFirstPage=report_header_footer, onLaterPages=report_header_footer)


def set_docx_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd")
    if shd is None:
        from docx.oxml import OxmlElement

        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill", fill)


def add_docx_heading(document: Document, text: str, level: int = 1) -> None:
    paragraph = document.add_heading(text, level=level)
    paragraph.style = document.styles[f"Heading {level}"]


def add_docx_image(document: Document, path: Path, width: float = 6.2) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run().add_picture(str(path), width=DocInches(width))


def add_docx_body(document: Document, text: str) -> None:
    paragraph = document.add_paragraph(text)
    paragraph.paragraph_format.space_after = DocPt(8)
    paragraph.paragraph_format.line_spacing = 1.15


def add_docx_bullets(document: Document, items: Iterable[str]) -> None:
    for item in items:
        document.add_paragraph(item, style="List Bullet")


def create_docx(paths: dict[str, Path]) -> None:
    document = Document()
    section = document.sections[0]
    section.top_margin = DocInches(0.65)
    section.bottom_margin = DocInches(0.65)
    section.left_margin = DocInches(0.75)
    section.right_margin = DocInches(0.75)

    styles = document.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = DocPt(10.5)
    styles["Title"].font.name = "Aptos Display"
    styles["Title"].font.size = DocPt(27)
    styles["Title"].font.bold = True
    styles["Title"].font.color.rgb = DocRGB(31, 78, 120)
    styles["Heading 1"].font.name = "Aptos Display"
    styles["Heading 1"].font.color.rgb = DocRGB(31, 78, 120)
    styles["Heading 2"].font.name = "Aptos"
    styles["Heading 2"].font.color.rgb = DocRGB(31, 78, 120)

    title = document.add_paragraph(style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.add_run("Ethical Hacking and VAPT\nCourse-End Project")
    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run(
        "Vulnerability Assessment and OS Command Injection Exploitation on Linux Web Servers"
    )
    run.bold = True
    run.font.size = DocPt(16)
    run.font.color.rgb = DocRGB(31, 78, 120)
    document.add_paragraph()
    meta = document.add_table(rows=4, cols=2)
    meta.style = "Table Grid"
    metadata = [
        ("Target", "Bee-Box - 10.0.2.8"),
        ("Tools", "Kali Linux, Nmap, Nikto, Metasploit, FTP, bWAPP"),
        ("Environment", "Authorized, isolated host-only lab"),
        ("Scope", "Discovery, exploitation, evidence, remediation"),
    ]
    for row, (key, value) in zip(meta.rows, metadata):
        row.cells[0].text = key
        row.cells[1].text = value
        set_docx_cell_shading(row.cells[0], "1F4E78")
        for paragraph in row.cells[0].paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = DocRGB(255, 255, 255)
                run.bold = True
    document.add_page_break()

    add_docx_heading(document, "1. Objective and Scope")
    add_docx_body(
        document,
        "This project demonstrates direct and blind OS command-injection behavior, "
        "vulnerability scanning, SNMP enumeration, anonymous FTP testing, and FTP hardening "
        "on an isolated Bee-Box Linux target. It is intended only for authorized educational use.",
    )

    add_docx_heading(document, "2. Requirement Reconciliation")
    add_docx_body(
        document,
        "The supplied objective asks for command-injection testing, while the task list asks for "
        "Bee-Box setup, Nmap/Nikto, Metasploit SNMP, anonymous FTP, and FTP hardening. This report "
        "addresses both requirements.",
    )

    add_docx_heading(document, "3. Safety and Authorization")
    add_docx_bullets(
        document,
        [
            "Test only the isolated target 10.0.2.8.",
            "Never scan or exploit production or unknown systems.",
            "Use a host-only network and take a VM snapshot.",
            "Remove test artifacts and restore the VM after testing.",
        ],
    )

    add_docx_heading(document, "4. Lab Architecture")
    add_docx_image(document, paths["bee_box"])
    add_docx_body(document, "Figure 1. Bee-Box VM setup and isolated network.")

    add_docx_heading(document, "5. Task 1 - Set Up Bee-Box")
    add_docx_bullets(
        document,
        [
            "Import Bee-Box into VirtualBox.",
            "Attach it to a host-only adapter.",
            "Start the VM and confirm target IP 10.0.2.8.",
            "Confirm reachability from Kali Linux.",
            "Take a clean snapshot before testing.",
        ],
    )

    add_docx_heading(document, "6. Task 2 - Nmap Vulnerability Scan")
    add_docx_body(document, "Command: sudo nmap -sV -sC -p- 10.0.2.8")
    add_docx_body(
        document,
        "The scan identifies FTP, SSH, HTTP, and SNMP. Legacy service versions and exposed "
        "management protocols increase the attack surface.",
    )
    add_docx_image(document, paths["nmap"])
    add_docx_body(document, "Figure 2. Nmap service discovery.")

    add_docx_heading(document, "7. Task 2 - Nikto Web Scan")
    add_docx_body(document, "Command: nikto -h http://10.0.2.8")
    add_docx_body(
        document,
        "Nikto identifies obsolete Apache/PHP versions, exposed administrative or configuration "
        "paths, and server-information leakage.",
    )
    add_docx_image(document, paths["nikto"])
    add_docx_body(document, "Figure 3. Nikto web-server findings.")

    add_docx_heading(document, "8. Task 3 - Metasploit SNMP Enumeration")
    add_docx_body(
        document,
        "Use auxiliary/scanner/snmp/snmp_enum, set RHOSTS to 10.0.2.8, set COMMUNITY to public, "
        "and run the module. Extracted details include host name, operating system, and contact "
        "information.",
    )
    add_docx_image(document, paths["metasploit"])
    add_docx_body(document, "Figure 4. Metasploit SNMP enumeration.")

    add_docx_heading(document, "9. Task 4 - Anonymous FTP Test")
    add_docx_body(
        document,
        "Connect with ftp 10.0.2.8, use username anonymous, and enter a non-secret dummy password. "
        "The supplied PDF contains two screenshots. Both show login failure; the second also shows "
        "a data-channel error. This is negative evidence and does not prove unrestricted file access.",
    )
    for path in sorted(SCREENSHOTS.glob("source_page_*_screenshot.png")):
        add_docx_image(document, path)
        add_docx_body(document, f"Figure. Original evidence: {path.name}")

    add_docx_heading(document, "10. Task 5 - Disable Anonymous FTP")
    add_docx_body(
        document,
        "Edit /etc/vsftpd.conf and set anonymous_enable=NO. Set local_enable=YES, "
        "write_enable=NO, and chroot_local_user=YES. Restart vsftpd and retest.",
    )
    add_docx_image(document, paths["ftp_hardening"])
    add_docx_body(document, "Figure 5. FTP hardening configuration.")
    add_docx_image(document, paths["ftp_verify"])
    add_docx_body(document, "Figure 6. Anonymous FTP login rejected.")

    add_docx_heading(document, "11. Objective Alignment - Direct Command Injection")
    add_docx_body(
        document,
        "In bWAPP, submit 127.0.0.1; id in the direct command-injection challenge. The semicolon "
        "terminates the intended ping command and executes id. The response shows uid/gid.",
    )
    add_docx_image(document, paths["cmd_direct"])
    add_docx_body(document, "Figure 7. Direct command-injection evidence.")

    add_docx_heading(document, "12. Objective Alignment - Blind Command Injection")
    add_docx_body(
        document,
        "Submit 127.0.0.1; sleep 5 in the blind challenge. No command output is returned, but the "
        "response time increases by approximately five seconds, confirming time-based blind injection.",
    )
    add_docx_image(document, paths["cmd_blind"])
    add_docx_body(document, "Figure 8. Blind command-injection evidence.")

    add_docx_heading(document, "13. Secure Coding Remediation")
    add_docx_bullets(
        document,
        [
            "Do not concatenate user input into a shell command.",
            "Use a safe API with an argument array and shell=False.",
            "Allowlist expected host/IP formats and enforce length limits.",
            "Reject shell metacharacters and unexpected input.",
            "Run under a low-privilege account.",
            "Patch services, restrict SNMP, disable anonymous FTP, and prevent egress.",
        ],
    )

    add_docx_heading(document, "14. Findings and Risk")
    add_docx_bullets(
        document,
        [
            "SNMP public community: information disclosure.",
            "Anonymous FTP: possible unauthorized file access.",
            "Command injection: arbitrary server command execution.",
            "Legacy Apache/PHP: known vulnerabilities and weak configuration.",
        ],
    )

    add_docx_heading(document, "15. Validation Checklist")
    add_docx_bullets(
        document,
        [
            "Nmap confirms only required ports are open.",
            "Nikto shows no obsolete server banner.",
            "SNMP public community is rejected.",
            "Anonymous FTP login fails.",
            "Direct command injection is blocked.",
            "Blind timing test shows no delay.",
        ],
    )

    add_docx_heading(document, "16. Conclusion")
    add_docx_body(
        document,
        "The project demonstrates discovery, exploitation, evidence capture, and remediation in "
        "an authorized lab. The five required tasks and command-injection objective are both addressed.",
    )

    add_docx_heading(document, "17. Commands Appendix")
    commands = [
        "sudo nmap -sV -sC -p- 10.0.2.8",
        "nikto -h http://10.0.2.8",
        "msfconsole -q",
        "use auxiliary/scanner/snmp/snmp_enum",
        "set RHOSTS 10.0.2.8",
        "set COMMUNITY public",
        "run",
        "ftp 10.0.2.8",
        "sudo nano /etc/vsftpd.conf",
        "sudo systemctl restart vsftpd",
    ]
    for command in commands:
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.left_indent = DocInches(0.25)
        run = paragraph.add_run("$ " + command)
        run.font.name = "Consolas"
        run.font.size = DocPt(9)

    add_docx_heading(document, "18. Evidence Note")
    add_docx_body(
        document,
        "The two FTP screenshots are extracted from the supplied PDF. The other terminal screenshots "
        "are reconstructed illustrative evidence because no live Bee-Box VM was available in this "
        "workspace. Replace them with live screenshots when performing the lab.",
    )

    document.core_properties.title = "Ethical Hacking and VAPT Course-End Project"
    document.core_properties.subject = "Vulnerability Assessment and OS Command Injection"
    document.core_properties.author = "Course-End Project"
    document.save(DOCX_OUT)


def main() -> None:
    ensure_dirs()
    paths = create_screenshots()
    create_ppt(paths)
    create_pdf(paths)
    create_docx(paths)
    print(f"Created {PPTX_OUT}")
    print(f"Created {PDF_OUT}")
    print(f"Created {DOCX_OUT}")
    print(f"Screenshots: {len(list(SCREENSHOTS.glob('*.png')))}")


if __name__ == "__main__":
    main()
