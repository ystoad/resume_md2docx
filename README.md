# resume_md2docx

## Why this exists

Formatting a resume is annoying. If you upload a well-formatted resume to an LLM and ask it to tailor the content, you'll usually get inconsistent formatting back, or you'll spend more time fighting the output than editing it yourself. This workflow separates the two problems: an LLM edits plain markdown text (which it's good at), and a script handles the DOCX formatting (via a DOTX template), so the output is consistent every time.

## Requirements

- Python installed
- `resume.md`, `constants.py`, and `Bob-McBobface-Resume-Aug-2026-testcompany-testrole.dotx` in the same folder as the script
- Your information filled into `constants.py`

## Workflow

1. Open `resume.md` and have your base resume content in place, following the existing markdown structure (headers, sections, bullets).
2. Upload the job description for the role you're applying to and resume.md to an LLM conversation.
3. Work back and forth with the LLM to align your resume to the job description. Use a prompt like:

   > Align or reposition my experience in the resume to match the job description. Follow the markdown template exactly — do not change the structure, headers, or formatting style.
   > Impact writing
   > Lead every bullet with the outcome, not the activity. Quantify the WHAT and the HOW.
   > Prefer durable, defensible numbers over precise figures that read small for the target level.
   > Match scale signals to the target level: omit a number if, at that level, it reads smaller than the role expects.
   > One idea per bullet. No stacking three clauses to force a keyword in.
   > Vary sentence openers and punctuation; avoid em-dashes in every line. Avoid text that reads machine-generated.
   > Formatting
   > Max 4 bullets per role; recent/relevant roles fuller, older roles 1-2 bullets.
   > Reverse-chronological. Consolidate multiple roles at one employer under a single dated company header to show tenure + promotion.
   > No trailing periods on bullets.
   > Keep the whole resume balanced: a 1-year role should not carry 6 bullets while a substantive prior role carries 1.
   
4. Paste the updated content back into `resume.md`, keeping the markdown format intact.
5. Run the script, passing the target company and role as arguments:

   ```
   python .\resume_md2docx.py testcompany testrole
   ```

6. The script converts `resume.md` into a formatted `.docx` using the DOTX template, so your final document always comes out consistent regardless of what the LLM changed in the text.
