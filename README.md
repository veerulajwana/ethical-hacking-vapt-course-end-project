# Ethical Hacking and VAPT - Course-End Project

This repository contains a complete course-end project on vulnerability assessment and OS
command injection on Linux web servers.

## Project Contents

- `Ethical_Hacking_VAPT_Course_End_Project_Report.pdf` - detailed project report
- `Ethical_Hacking_VAPT_Course_End_Project_Report.docx` - editable Word report
- `Ethical_Hacking_VAPT_Course_End_Project.pptx` - presentation
- `generate_project.py` - script used to regenerate the report, presentation, and screenshots
- `assets/screenshots/` - generated and extracted evidence screenshots
- `problem_statement.pdf` - supplied course-end project statement

## Covered Tasks

1. Set up Bee-Box in an isolated virtual environment.
2. Scan the target with Nmap and Nikto.
3. Enumerate weak SNMP configuration with Metasploit.
4. Test anonymous FTP access.
5. Disable anonymous FTP access and verify the change.

The project also covers direct and blind OS command injection, secure coding remediation,
system hardening, findings, impact, and validation.

## Authorized Lab Use

Use this project only on systems that you own or have explicit permission to test. The example
target address is `10.0.2.8` in an isolated Bee-Box lab. Do not run these commands against
production or unknown systems.

## Regenerate the Deliverables

Install the required Python packages:

```powershell
py -3 -m pip install python-pptx python-docx pillow pymupdf reportlab
```

Run:

```powershell
py -3 generate_project.py
```

The script creates the PPTX, PDF, DOCX, and screenshot assets in this folder.

## Evidence Note

The FTP screenshots were extracted from the supplied problem statement. Other terminal
screenshots are reconstructed illustrative evidence and should be replaced with live
screenshots when the lab is performed.
