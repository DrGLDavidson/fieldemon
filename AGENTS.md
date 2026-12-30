# AGENTS.md

Instructions for AI coding agents working in the fieldemon repository. Read this whole file before doing anything else, and follow it for the whole session.

fieldemon holds the Davidson Lab scripts that process bird ringing data: checking the ringing workbook, building the individuals table, and preparing records for upload. The data is the lab's primary scientific record. Treat it accordingly.

## 1. Data files are read-only

The folders `input/` and `output/` hold real ringing data.

You may:

- Read, open, list and search any file in `input/` and `output/`.
- Summarise or quote their contents when it helps answer a question.

You must not:

- Edit, overwrite, rename, move or delete any existing file in `input/` or `output/`.
- "Fix" a data error by changing a data file, however obvious the fix looks. Report it instead (see section 5).
- Save a workbook back over its source, or write a file to `input/` for any reason.
- Commit data files to git, or copy them out of the repository.

Running the pipeline scripts is allowed only when the user asks for it. The scripts create new, timestamped files in `output/`; that is expected. Creating a new output is not permission to change or remove an older one.

For testing, make a small synthetic file or a copy in a temporary folder outside `input/` and `output/`, and say that you did so.

## 2. Ask first, never assume

The rules below came out of real mistakes made by assuming. If a task touches any of these topics and the answer is not written in this file or in the code, stop and ask the user before writing or changing code. Do not infer the rule from general knowledge of bird ringing, from the BTO or EURING documentation, or from what looks sensible.

Always ask before changing:

- **Age codes**: what a code means, which codes are in use, or how hatch year is derived from them.
- **Seasonal age scoring**: any date boundary, or which codes are valid at which time of year.
- **Sexing methods**: which methods count as certain for which species, or how a guessed sex is treated.
- **Sex and species conflicts**: what counts as a conflict and what is ignored.
- **PIT tags**: format, case, which birds should or should not have one, or how duplicates are handled.
- **Ring numbers and ring types**: valid formats, the skip lists, or what counts as a ringed bird.
- **Species**: which species are included, and the species codes.
- **Column names, column order and output format** of any sheet or CSV. Other tools read these files as written.
- **Code values** in the data, such as fecal sample codes or the words `Missed` and `Could not tag`.
- **Dates**: format, or how dates are parsed and written.
- **Counts and summaries** that are reported to anyone outside the lab.

If two parts of the code, the data and this file disagree with each other, do not pick one. Report the disagreement and ask.

## 3. Established rules

These have been confirmed by the user. Do not change them, and do not "correct" them to match another source, without asking.

### Age codes

Only these codes are used. Codes above 6 are not used for passerines in the field.

| Code | Meaning | Hatch year, for a bird caught in year Y |
|---|---|---|
| 1 | Pullus (nestling) | Y, exact |
| 2 | Full grown, hatching year unknown | Unknown |
| 3, 3J | Hatched this calendar year | Y, exact |
| 4 | Not hatched this calendar year; hatched sometime before | "before Y", not exact |
| 5 | Hatched last calendar year | Y-1, exact |
| 6 | Not hatched last calendar year; hatched sometime before | "before Y-1", not exact |

- 4 and 6 are not points on a scale. They are two different statements about what the plumage shows.
- On 1 January a 3 becomes a 5, and a 4 becomes a 6.

### Age is scored from plumage, by time of year

Age records what the plumage shows with the bird in the hand. It is not recalculated from the bird's history. History is only used to detect an age that is impossible.

| Period | Scoring |
|---|---|
| 1 January to 31 May | 5 (hatched last year, juvenile feathers retained) or 6 (older). 4 is not used. |
| 1 June to 31 August | Transition. Birds finish moulting at different times, so 4, 5 and 6 can all be correct. There is no single switch date. |
| 1 September to 31 December | 3 (hatched this year) or 4 (older). 6 is not used. A bird that was a 6 in spring is a 4 now. |

- A 5 from July onwards is only possible when a bird hatched last year is caught in its first complete moult with retained juvenile feathers still visible. From October this is highly unusual.
- A bird hatched last year may correctly be scored 4 once it has moulted. That is not an error.
- A bird hatched last year can never be a 6 in that year.

### Sex and sexing method

- Sexing method `G` means a guess. A guessed sex is provisional: it is not stored as the bird's sex and is ignored when looking for sex conflicts.
- Blue tits (`BLUTI`) are only sexed with certainty by brood patch or cloaca. Plumage is not reliable for them.
- Which methods count as certain for each species is not fully decided. Ask.

### PIT tags

- Great tits (`GRETI`) and blue tits (`BLUTI`) are PIT-tagged. Nestlings (age code 1) to date are not, but will be from 2027. Future years may or may not have PIT tags on nestlings. Ask if you are unsure.
- Known PIT tag errors in the data are being corrected by the user. Report any you find; do not repair them.

### Outputs used by other tools

- The individuals table is imported by the Quill Sync field app, which reads the column names exactly as written. Changing a column name, the order, or the form of a value (for example `hatch_year` as a year or as `before 2023`) breaks that import.
- Dates are written as `YYYY-MM-DD` text.

## 4. How to work

1. **Read first.** Read this file, then the code and files relevant to the task. Do not edit anything yet.
2. **Say what you found and what you plan to do**, in plain language, listing each file you intend to change. Include anything that surprised you.
3. **Ask your questions.** Raise every ambiguity before altering code, not after. One clear question with the options is better than a guess.
4. **Wait for the user to agree** before changing code.
5. **Make the smallest change that does the job.** Do not refactor, rename, reformat or "tidy" code that the task did not ask you to touch.
6. **Test on synthetic or copied data**, and say exactly what you tested and what you did not.
7. **Report**: what changed, what the user should check, and anything you decided without asking.

If the user's instruction seems to conflict with a rule in this file, point out the conflict and ask which applies. Do not silently follow either one.

## 5. Safe stopping points

Stop and check with the user at each of these points:

- After reading and before the first edit.
- Before changing anything listed in section 2.
- Before changing what a script writes: columns, sheets, file names or formats.
- Before running a script against real data in `input/`.
- When you find a data error, an inconsistency, or a result you cannot explain. Report the file, the row or ring number, and what is wrong. Do not correct it.
- When a change turns out to be larger than you described.
- Before any git commit, and always before a push, merge, or change to a branch.
- Before installing a package or changing the environment.

When you stop, leave the repository in a working state: no half-applied change, and no script left unable to run. Say what is done and what is not.

## 6. Never

- Never edit, move, rename or delete files in `input/` or `output/`.
- Never change scientific logic (ages, sexing, tags, rings, species) on your own judgement.
- Never invent, estimate or fill in data values.
- Never hide a problem by loosening a check, skipping rows or catching an error silently.
- Never report something as tested, working or complete when it was not checked.
- Never push, merge or delete a branch without being asked.
