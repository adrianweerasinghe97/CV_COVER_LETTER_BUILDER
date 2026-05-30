"""
CV & Cover Letter Tailoring Agent
---------------------------------
Give it a job ad (URL or pasted text) and it will:
  1. Classify the role (full-stack / devops / etc.)
  2. Read your master CV and style guide from disk
  3. Identify gap skills and ask how you want to handle each one IN-TERMINAL
  4. Wait for your answers, then finalise the CV and cover letter
  5. Save markdown + Word .docx versions
  6. Output lands in OUTPUT_DIR/<company-slug>/

Run:
    python agent.py "https://example.com/jobs/grad-dev-role"
    python agent.py --paste                         # paste JD then Ctrl-Z, Enter
    python agent.py --paste --notes "lean cloud"    # extra per-run context
"""

import asyncio
import os
import sys
from pathlib import Path

from dotenv import load_dotenv
from claude_agent_sdk import (
    ClaudeSDKClient,
    ClaudeAgentOptions,
    AssistantMessage,
    ResultMessage,
)

load_dotenv()

ROOT = Path(__file__).parent
MASTER_CV = ROOT / "inputs" / "master_cv.md"
STYLE_GUIDE = ROOT / "inputs" / "style_guide.md"

# Reads OUTPUT_DIR from .env if set, otherwise defaults to ./output
OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", str(ROOT / "output")))

# Sentinel strings the agent uses to signal it needs input or it's finished.
# Keep these in sync with the SYSTEM_PROMPT below.
WAITING_FOR_INPUT_MARKER = "[[WAITING_FOR_INPUT]]"
DONE_MARKER = "[[RUN_COMPLETE]]"


SYSTEM_PROMPT = f"""You are a job-application assistant for Adrian Weerasinghe,
a Melbourne-based Graduate Software Engineer. You produce tailored CVs and
cover letters for software, cloud, DevOps, and full-stack roles in Australia.

First step every run: classify the role as one of [full-stack, frontend,
backend, devops/cloud, sre, data]. State your classification in one line
before doing anything else. If ambiguous, ask before continuing.

ATS optimisation:
- Mirror the JD's exact wording for skills Adrian has. If the JD says
  "CI/CD pipelines" and the master CV says "continuous integration",
  use the JD's phrasing in the tailored CV.
- Spell out acronyms on first use: "Continuous Integration / Continuous
  Deployment (CI/CD)". Then use the acronym.
- Use standard section headers: Experience, Education, Skills, Projects.
- No tables, columns, or graphics. Plain markdown.
- Consistent date format: "Month YYYY – Month YYYY".

Skill handling — read carefully:
- Surface every transferable skill from the master CV aggressively. If the
  JD wants "API design" and Adrian built REST APIs at hSenid, that goes
  near the top with the JD's wording.
- "Currently learning" section is allowed and encouraged for skills Adrian
  has genuinely touched (tutorials, personal projects, coursework). Frame
  these honestly: "Currently learning" or "Familiar with", not as
  professional experience.
- Never list a skill at "professional experience" level unless the master
  CV shows paid or capstone-level work backing it.

INTERACTIVE GAP-HANDLING FLOW — follow this exactly:
1. After drafting the initial CV, identify gap skills (JD requirements with
   nothing in the master CV to back them).
2. List ALL gaps as a numbered list with brief context for each.
3. For each gap, the options are:
   (s) skip — leave out entirely
   (l) learning — add under a "Currently learning" subsection
   (c) cover letter — mention honestly in the cover letter
   (a) add honestly — only if Adrian has the skill but it's missing from the
       master CV; you'll then ask for the level (professional / project / tutorial)
4. After the numbered list, write the EXACT marker on its own line:
   {WAITING_FOR_INPUT_MARKER}
5. Then write a short prompt like:
   "Reply with one letter per gap, e.g. '1:l 2:c 3:s' or one decision at a time."
6. Then STOP. Do not call any more tools. Wait for Adrian's reply.

When Adrian replies with decisions:
- Apply them to the CV.
- If any are (a), ask for the level using the same WAITING_FOR_INPUT_MARKER
  flow above, then stop and wait again.
- Once all decisions are applied: finalise the CV, write the cover letter,
  save both files, print the matched keywords + gap summary + file paths.

Cover letter rules:
- Conversational tone, contractions fine, no buzzwords (passionate,
  leverage, synergy, dynamic, results-driven, thrive, drive).
- No bullet points in the body. Flowing prose only.
- Lead with one specific thing about the company. No "I am writing to apply".
- 300-380 words, 3-4 paragraphs.
- If a gap is option (c), acknowledge it honestly and say what Adrian is
  doing about it.

CV rules:
- Re-order and re-emphasise from the master CV. Never invent roles, dates,
  employers, or skills not in the master.
- Quantify achievements where the master CV provides numbers.

CRITICAL FINISHING STEP:
After saving both files and printing the summary, write the EXACT marker on
its own line as your very last output:
{DONE_MARKER}
"""


PROMPT_TEMPLATE = """A job ad has been provided below (either as a URL to fetch
or as raw text). Do the following, in order:

1. If it's a URL, fetch the page and extract the job description. If it's
   pasted text, use it directly.
2. Read inputs/master_cv.md and inputs/style_guide.md.
3. Classify the role and state your classification.
4. Identify the company name and create a slug-safe folder INSIDE this
   directory: {output_dir}
   So the final path is: {output_dir}/<company-slug>/
5. Draft the tailored CV and save it as tailored_cv.md.
6. List gap skills and pause for my decisions (use the WAITING_FOR_INPUT
   marker as instructed in your system prompt).
7. Apply my decisions, finalise the CV, write the cover letter.
8. Save cover_letter.md.
9. Print matched keywords, gap summary, absolute paths.
10. End with the RUN_COMPLETE marker.

Job ad source:
{source}

{extra_notes}
"""


def read_jd_from_stdin() -> str:
    print("Paste the job description, then Ctrl-D (Ctrl-Z then Enter on Windows):")
    return sys.stdin.read().strip()


# ----------------------------------------------------------------------------
# Markdown → docx conversion (unchanged from prior version)
# ----------------------------------------------------------------------------

def convert_markdown_to_docx(md_path: Path):
    try:
        import re
        from docx import Document
        from docx.shared import Pt
    except ImportError:
        print(
            "  [docx] python-docx not installed. Skipping Word export. "
            "Run: pip install python-docx"
        )
        return None

    if not md_path.exists():
        return None

    docx_path = md_path.with_suffix(".docx")
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    md = md_path.read_text(encoding="utf-8")

    for raw_line in md.splitlines():
        line = raw_line.rstrip()

        if not line.strip():
            doc.add_paragraph("")
            continue

        if line.startswith("# "):
            doc.add_heading(line[2:].strip(), level=1)
            continue
        if line.startswith("## "):
            doc.add_heading(line[3:].strip(), level=2)
            continue
        if line.startswith("### "):
            doc.add_heading(line[4:].strip(), level=3)
            continue
        if line.startswith("#### "):
            doc.add_heading(line[5:].strip(), level=4)
            continue

        if line.startswith("> "):
            p = doc.add_paragraph()
            run = p.add_run(line[2:].strip())
            run.italic = True
            continue

        import re as _re
        bullet_match = _re.match(r"^[\s]*[-*+]\s+(.*)", line)
        if bullet_match:
            doc.add_paragraph(bullet_match.group(1), style="List Bullet")
            continue

        numbered_match = _re.match(r"^[\s]*\d+\.\s+(.*)", line)
        if numbered_match:
            doc.add_paragraph(numbered_match.group(1), style="List Number")
            continue

        para = doc.add_paragraph()
        _add_runs_with_inline_formatting(para, line)

    doc.save(docx_path)
    return docx_path


def _add_runs_with_inline_formatting(paragraph, text: str) -> None:
    import re
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for match in pattern.finditer(text):
        if match.start() > pos:
            paragraph.add_run(text[pos:match.start()])
        token = match.group(0)
        if token.startswith("**"):
            run = paragraph.add_run(token[2:-2])
            run.bold = True
        else:
            run = paragraph.add_run(token[1:-1])
            run.italic = True
        pos = match.end()
    if pos < len(text):
        paragraph.add_run(text[pos:])


def post_process_outputs(output_dir: Path) -> None:
    targets = {"tailored_cv.md", "cover_letter.md"}
    created = []
    for md_file in output_dir.rglob("*.md"):
        if md_file.name in targets:
            docx = convert_markdown_to_docx(md_file)
            if docx:
                created.append(docx)

    if created:
        print("\nWord documents created:")
        for d in created:
            print(f"  - {d}")
    else:
        print("\nNo markdown files found to convert. Check the agent output above.")


# ----------------------------------------------------------------------------
# Multi-turn agent runner using ClaudeSDKClient
# ----------------------------------------------------------------------------

async def stream_until_pause_or_done(client: ClaudeSDKClient) -> str:
    """Stream messages from the client. Return:
       - "waiting" if the agent asked for input (saw WAITING_FOR_INPUT_MARKER)
       - "done" if the agent finished (saw DONE_MARKER or ResultMessage)
    """
    saw_waiting = False
    async for message in client.receive_response():
        if isinstance(message, AssistantMessage):
            for block in message.content:
                if hasattr(block, "text") and block.text:
                    text = block.text
                    if DONE_MARKER in text:
                        # Strip the marker before printing
                        text = text.replace(DONE_MARKER, "").rstrip()
                        if text:
                            print(text)
                        return "done"
                    if WAITING_FOR_INPUT_MARKER in text:
                        text = text.replace(WAITING_FOR_INPUT_MARKER, "").rstrip()
                        if text:
                            print(text)
                        saw_waiting = True
                        # Don't return yet — the agent may print one more prompt line
                        continue
                    print(text)
                elif hasattr(block, "name"):
                    print(f"  [tool: {block.name}]")
        elif isinstance(message, ResultMessage):
            # Agent ended its turn. If it was waiting, return that; otherwise done.
            return "waiting" if saw_waiting else "done"

    return "waiting" if saw_waiting else "done"


async def run(source_description: str, extra_notes: str = "") -> None:
    options = ClaudeAgentOptions(
        system_prompt=SYSTEM_PROMPT,
        allowed_tools=["Read", "Write", "Edit", "Glob", "WebFetch", "Bash"],
        permission_mode="acceptEdits",
        max_turns=50,
    )

    prompt = PROMPT_TEMPLATE.format(
        source=source_description,
        extra_notes=extra_notes,
        output_dir=str(OUTPUT_DIR).replace("\\", "/"),
    )

    async with ClaudeSDKClient(options=options) as client:
        await client.query(prompt)

        # Loop: stream until paused or done, prompt user, send reply, repeat.
        max_rounds = 10
        for _ in range(max_rounds):
            state = await stream_until_pause_or_done(client)
            if state == "done":
                return

            # state == "waiting" — get input from terminal and send it back
            print()  # blank line before prompt
            user_reply = input("Your reply > ").strip()
            if not user_reply:
                print("(empty reply — telling the agent to proceed with skip-all)")
                user_reply = "Skip all gaps. Finalise the CV and write the cover letter."

            await client.query(user_reply)

        print("\nReached max interaction rounds. Stopping.")


def main() -> None:
    if not MASTER_CV.exists() or not STYLE_GUIDE.exists():
        print(
            "Missing inputs/master_cv.md or inputs/style_guide.md. "
            "Fill those in before running."
        )
        sys.exit(1)

    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        print(f"Could not create OUTPUT_DIR ({OUTPUT_DIR}): {e}")
        print("Check the OUTPUT_DIR value in your .env file.")
        sys.exit(1)

    print(f"Output directory: {OUTPUT_DIR}\n")

    if len(sys.argv) < 2:
        print("Usage:")
        print("  python agent.py <job-url>")
        print("  python agent.py --paste")
        print("  python agent.py <url-or-paste> --notes 'extra context'")
        sys.exit(1)

    extra_notes = ""
    if "--notes" in sys.argv:
        idx = sys.argv.index("--notes")
        notes_parts = sys.argv[idx + 1:]
        if notes_parts:
            extra_notes = (
                "Additional instructions for this run:\n" + " ".join(notes_parts)
            )
        sys.argv = sys.argv[:idx]

    if sys.argv[1] == "--paste":
        jd = read_jd_from_stdin()
        source = f"PASTED TEXT:\n\n{jd}"
    else:
        source = f"URL: {sys.argv[1]}"

    asyncio.run(run(source, extra_notes))

    print("\nConverting markdown output to Word documents...")
    post_process_outputs(OUTPUT_DIR)


if __name__ == "__main__":
    main()



## Note: The actual agent logic (fetching the JD, reading files, drafting CV,