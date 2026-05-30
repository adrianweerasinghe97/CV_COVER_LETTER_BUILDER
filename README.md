# CV Tailor Agent

A command-line AI agent that takes a job description and produces a tailored,
ATS-safe CV plus a cover letter in the user's voice. Built on the
[Claude Agent SDK](https://docs.claude.com/en/api/agent-sdk/overview).

It's interactive — when the agent finds skills mentioned in the job ad that
aren't in the master CV, it pauses, lists them, and asks how each should be
handled (skip, mention as "currently learning", address in the cover letter,
or add with a level qualifier). The user stays in control of every claim that
goes on the document.

---

## What it does

1. Reads a master CV and a personal style guide from disk.
2. Takes a job description (URL or pasted text).
3. Classifies the role (full-stack, frontend, backend, devops/cloud, etc.).
4. Drafts a tailored CV that mirrors the JD's wording for skills the user
   actually has, and surfaces matching experience near the top.
5. Identifies gap skills and asks the user how to handle each one.
6. Finalises the CV and writes a 300–380 word cover letter following the
   user's style guide.
7. Saves markdown copies, then auto-converts them to two Word documents:
   a single-column ATS-safe version and a two-column "human-friendly"
   version.

## Example output

A tailored CV and cover letter end up at:

```
output/
└── company-name/
    ├── tailored_cv.md           markdown source
    ├── tailored_cv_ATS.docx     single-column, ATS-safe
    ├── tailored_cv_styled.docx  two-column, human-friendly
    ├── cover_letter.md
    └── cover_letter.docx
```

---

## Design decisions

A few choices worth flagging since they're the interesting part of the build:

**Two-phase interactive flow.** The agent SDK's `query()` function runs once
and exits. To support a "stop and ask the user" mid-execution, the agent uses
`ClaudeSDKClient` (a persistent session) and signals with `[[WAITING_FOR_INPUT]]`
and `[[RUN_COMPLETE]]` markers in its output. The main loop streams the
agent's messages, captures those markers, prompts the user in the terminal,
and sends the reply back into the same session. This is the same pattern that
would later let a web frontend pause for user input mid-run.

**Two docx formats from one markdown source.** ATS parsers commonly choke on
multi-column layouts, so the ATS submission version is deliberately
single-column with standard section headers. The "styled" version is the
common Australian two-column resume template (blue banner, sidebar for
skills/education) for direct-to-human channels (networking, careers fairs,
direct email to hiring managers). Same content, different deliverable.

**Gap-skill workflow keeps the human in the loop.** The agent never adds a
skill that isn't already in the master CV. When it finds JD requirements
without backing evidence, it asks. This is intentional — the value of the
tool is faster *honest* tailoring, not automated fabrication. The four
options (`skip`, `learning`, `cover letter`, `add honestly`) cover the
legitimate ways to handle a gap; `add honestly` further asks for the level
(professional, project, tutorial) so the framing matches reality.

**Master CV as single source of truth.** All tailoring is reordering and
re-emphasis. The agent reads `inputs/master_cv.md` every run and is
explicitly forbidden from inventing employers, dates, or skills.

---

## Tech

- Python 3.10+
- [`claude-agent-sdk`](https://pypi.org/project/claude-agent-sdk/) — agent
  loop, tool execution, persistent sessions
- `python-docx` — Word document generation
- `python-dotenv` — local env var management
- Custom markdown → docx styler (`cv_styler.py`, `cv_styler_twocol.py`)
  with subtle typography choices (letter-spaced section headers, right-aligned
  dates beside role titles, ATS-friendly Calibri base)

---

## Setup

```bash
# 1. Clone and enter
git clone https://github.com/<your-username>/cv-tailor-agent.git
cd cv-tailor-agent

# 2. Create and activate a venv
python -m venv .venv
source .venv/bin/activate            # macOS / Linux
# or on Windows:
.venv\Scripts\Activate.ps1

# 3. Install dependencies
pip install -r requirements.txt

# 4. Install the Claude Code CLI (the SDK shells out to it)
npm install -g @anthropic-ai/claude-code

# 5. Set up your API key
cp .env.example .env
# then edit .env and paste your sk-ant-... key
```

Get an API key at [console.anthropic.com](https://console.anthropic.com/).
You'll need a small amount of pay-as-you-go credit — runs cost on the order of
a few cents each.

## Fill in your details

```bash
cp inputs/master_cv.example.md inputs/master_cv.md
cp inputs/style_guide.example.md inputs/style_guide.md
```

Then open both files and replace the placeholders with your actual content.
The master CV is the most important step — the agent can only reorder and
re-emphasise what's in there, it can't invent anything. Be exhaustive.

## Run

```bash
# paste a job description directly
python agent.py --paste

# or fetch from a URL (works for most public job pages; falls back gracefully)
python agent.py "https://example.com/jobs/cloud-engineer"

# per-run notes that don't belong in the master CV
python agent.py --paste --notes "lean security-heavy, this is a SOC role"
```

When the agent pauses for gap skills, type your decisions and hit Enter.
Examples that work:

```
1:l 2:c 3:s             handle each gap in order
add Flutter as learning, skip the rest          natural language works too
```

Output lands in `./output/<company-slug>/` by default. Set `OUTPUT_DIR` in
`.env` to write somewhere else (e.g. a OneDrive folder so the docs sync to
your phone).

---

## Customising the styling

Both docx stylers expose their colour palette and type scale at the top of
the file. To switch the accent colour or font size, edit the constants in
`cv_styler.py` (for ATS) or `cv_styler_twocol.py` (for styled):

```python
ACCENT = RGBColor(0x1A, 0x3C, 0x5E)     # deep navy
RULE_GREY = "C8C8C8"                     # section divider rule
NAME_SIZE = 24
SECTION_SIZE = 11.5
BODY_FONT = "Calibri"
```

---

## Project structure

```
cv-tailor-agent/
├── agent.py                       main entrypoint and agent loop
├── cv_styler.py                   markdown → single-column docx (ATS)
├── cv_styler_twocol.py            markdown → two-column docx (styled)
├── requirements.txt
├── .env.example
├── inputs/
│   ├── master_cv.example.md       fill in your real CV content
│   └── style_guide.example.md     fill in your cover letter voice
└── output/                        generated CVs land here (gitignored)
```

---

## What this is not

A magic "get hired" button. The agent is a force multiplier on
**honest** tailoring — the upstream quality of the master CV and the user's
own judgement still matter most. The most valuable side effect of using it
turns out to be the running list of gap skills the JD market wants but the
user doesn't yet have. That's career-planning information, not just an
application-tailoring input.

---

## Licence

MIT.
