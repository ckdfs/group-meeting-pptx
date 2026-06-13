# Group Meeting Workflow

## Deck shape

Use this sequence unless the user gives a stronger structure:

1. **Cover** — report title, date, presenter.
2. **汇报内容** — a short numbered list of the workstreams covered, i.e. what was
   done since the last meeting. This is the deck's table of contents.
3. **Sections** — one group of slides per technical workstream. Sections are
   delimited simply by the banner title changing; there are no separate divider
   slides.
4. **Within a workstream** — motivation or requirement, principle or derivation,
   implementation or experiment, results, remaining issue.
5. **Next steps** — what will be done before the next meeting.
6. **Closing** — 谢谢！ slide.
7. **Backup slides** — dense derivations, component selection, circuit/noise
   analysis, full tables, extra plots; placed after the closing slide.

## Content rules

- Prefer exact engineering language over polished storytelling.
- Keep the presenter accountable: state what changed, what was measured, what is
  still uncertain, and what decision is needed.
- One main technical point per slide, but allow supporting formulas and parameter
  tables where they are needed for reproducibility.
- For algorithms, show the signal path: measurement → model → control variable →
  actuator command.
- For experiments, show instrument settings, measurement method, expected value,
  observed value, and whether the result passes.
- For component or circuit decisions, show the requirement, the candidate
  comparison, the selected part, and the risk.

## Group meeting tone

- Assume the audience can read equations and wants implementation detail.
- Avoid conference-talk compression — the point of the meeting is technical
  review, so detail is the deliverable, not a distraction.
- Put unfinished work and open problems in the main deck, not hidden away.
- Move only truly optional derivations or lookup-heavy detail into backup slides.
