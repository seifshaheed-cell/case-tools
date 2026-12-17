# Copy-paste prompts for the Claude chat app

**Version 6: white slides, key takeaways always on the right, and a memory card to present without reading.** See all the options for the left side in the slide kit guide. Use one chat for everything. Send the prompts in order. Fill in the [brackets] first.

| Prompt | Minute | What you get |
|---|---|---|
| P1 | 4 | A visual page that explains the case, and the strange data |
| Talk | 9 | Your questions about the case, answered |
| P2 | 14 | Your answer attacked, and the numbers checked |
| P3 | 20 | The story: every title, and why the slide is there |
| P4 | 25 | The PowerPoint, made with [slide_kit.py](plugins/consulting-case/skills/consulting-case/scripts/slide_kit.py) |
| P4-B | 25 | Only if you can't attach the slide kit |
| P5 | 37 | Your edits, all together |
| P6 | 42 | Your memory card and your talk |
| Drill | any | A memory test: one question at a time |
| P7 | 53 | Devil's advocate |
| Plan B | 35 | Only if the PowerPoint fails |

---

## P1. Understand the case

Attach **two files**: the Word document and [slide_kit.py](plugins/consulting-case/skills/consulting-case/scripts/slide_kit.py). Then send:

```text
I have 60 minutes to solve the attached case and build a short presentation for a senior partner. The Word document is the only source. The slide kit (plugins/consulting-case/skills/consulting-case/scripts/slide_kit.py) is only for making slides later: look only at the guide at the top for now. If you got the kit as a .txt file or as pasted text, save it as slide_kit.py first, without any change. Use simple English and short lines.

Read everything: text, tables, graphs, footnotes, emails, interviews. Check the data with code. Do NOT recommend anything yet.

The graphs are often pictures, so they are not in the text. Take them out of the Word file with code (unzip word/media and word/charts) and look at every one. A long document has a lot that is not useful: find what answers the question.

Look for strange data:
   - totals that don't add up
   - outliers
   - mixed units, currencies, or months and years
   - averages that hide very different groups
   - mix effects (the total moves only because the share of each group changed)
   - opinions in emails or interviews that the numbers don't support
   - interesting data that does not help answer the question
   - graphs that mislead: the axis does not start at 0, or the graph does not match the tables

Then give me two things.

A. ONE VISUAL PAGE (an HTML artifact) that explains the case to someone who sees it for the first time. Very simple English, large text, navy and light blue, no external files. Use these parts, in this order:
   1. THE QUESTION: copy it word for word. Who decides? Target, deadline and limits.
   2. THE CLIENT: one line, and a simple picture of how it makes money, as boxes with arrows and real numbers.
   3. WHAT HAPPENED: 2 or 3 key numbers and one simple chart.
   4. WHO SAYS WHAT: person | what they say | do the numbers support it? (yes / no / can't check)
   5. STRANGE DATA: the 6 most important points: where | what is strange | why it matters
   6. READ THESE YOURSELF: the 5 tables or graphs that matter most, with section number and why.
   7. HARD WORDS: up to 5 words from the case, one line each.
   Write the table or figure number next to every number. Facts only, no advice. Make it in one go and don't polish it: speed matters. If you can't make an artifact, write the same parts as text.

B. IN THE CHAT, 120 words maximum:
   - the case in 3 short lines
   - three possible answers (an answer can combine actions), one line each, with the one number that would prove it or kill it
   - then ask me to explain the case back to you in two sentences

Never invent data. If something is missing, say "missing".
```

---

## Talk. Ask about the case

```text
I will now ask questions about the case until I understand it. For each question:
- answer first, in 80 words or fewer, in very simple English
- use one real number and say which table it comes from
- say clearly if it is a fact, an opinion in the case, or your own idea
- if I understood something wrong, correct me at once
Don't choose the answer for me, and don't start on the slides.
```

Good questions: "Explain this like I am 12." "Which table matters most, and why?" "What would make this idea fail?" "I think __. Am I right?"

---

## P2. Attack my answer

```text
My answer is: [YOUR ANSWER IN ONE SENTENCE], because [REASON 1], [REASON 2], [REASON 3].

Test it with code. Be a devil's advocate: try to prove me wrong first. Start your reply with the 3 strongest attacks on my answer, one line each, and say if each attack is serious or not.

1. Rebuild the tables you need in code. Convert everything to one currency, one unit and one period.
2. Test my answer and the other possible answers. Split every important average into its groups.
3. Give me the 3 findings that matter most. They must not overlap, and together they must answer the question. For a yes/no question, these are 3 reasons. For each one: one number, and "this means...".
4. Calculate what the answer is worth to the client, and compare it with the target in the case. Show one-time costs separately. Say if the target is reached in the first year, or only later as a yearly rate.
5. Check each key number a second way. Go back to the document and estimate it with round numbers in 2 or 3 steps. Show a table:
   key number | by code | by quick estimate | gap % | which table and row the inputs come from
   If a gap is over 10%, say if it is only rounding or a real mistake. Fix mistakes before you continue.
   If another table in the document shows the same number, compare with it too.
6. List every assumption that is yours and not in the document. Which ONE assumption, if wrong, would change the answer? Show the result both ways.

The best answer is the safest one that reaches the target, not always the highest number. If my answer gives more but is riskier, say by how much.

Finish with: my answer is right / partly right / wrong, and the best answer in one sentence.
Maximum 450 words. Show results, not code. Don't build slides yet.
```

---

## P3. Write the story

```text
My decision:
ANSWER: [ONE SENTENCE]
X: [FINDING 1]
Y: [FINDING 2]
Z: [FINDING 3]
(If I write "use yours", use the 3 findings you gave me.)
Give X, Y and Z a short name each, 2 words or fewer. Use the same names on every slide.

Write the storyline for 5 main slides and 3 backup slides. No PowerPoint yet.

First choose the type of story from the client's question, and tell me your choice in one line. If I write "actions" or "reasons", use that.
   - ACTIONS: the question is "what should we do?" or "how?". X, Y and Z are three actions.
   - REASONS: a yes/no question. X, Y and Z are three reasons for our yes or no. All three support the same answer, and each one is a reason, not an action. The best argument against us goes on slide 5 as the risk.
   - The client asks both: the answer starts with yes or no and the number that decides it. Then X, Y and Z are the actions.

Main slides:
1. Executive summary: the answer, then X, Y, Z with one number each, and the result
2. X: for actions, the problem, what to do and what it is worth. For reasons, the reason, the proof and what it means for the decision
3. Y: same
4. Z: same
5. Biggest risk and next steps. If the answer is no, show what to do instead. In the takeaways, "when we pause" becomes "what must change before we say yes"

6. "Appendix" divider

Backup slides:
7. Backup for X: the title says the result, for example "The fee adds SAR 6 million a year"
8. Backup for Y: same style
9. Backup for Z: same style
Each backup shows: inputs, steps, result, and the source table.

Each slide must link to the one before it.

Use the guide at the top of slide_kit.py.
Every finding slide looks the same: the proof on the left (about 70%), 3 key takeaways on the right, and one line at the bottom.
Slides 2 to 4: choose the ONE left side that proves the finding best, and say why in 8 words or fewer.
   - numbers that explain why: waterfall, bars, stacked, grouped, lines
   - status, options or many units: table (with lights or colours), compare, matrix
   - logic: tree, process, columns
   A chart is not always needed. Use one only when the reader understands faster with it. It must show WHY, not only how much. Use at least 2 different left sides.
Slide 5 is the plan: first 30 days, then later periods that end at the deadline in the case. Risk and control are on the right.
Slides 7 to 9 are "backup": short equations, A × B = C, with the source table under each number, the main assumptions, and the result if we are wrong.

HOW TO WRITE
Titles: one sentence, 12 to 20 words, maximum 2 lines. Use this pattern: what is fine or what we see + the problem + what it means. Connect the parts with "but" or ";". Put 1 or 2 numbers or dates in it. Be honest: if our answer solves only a part, the title says so. No topic titles, no big words like "significant" or "transform". Every number in a title must also be on the slide.
   Good: "The average store looks healthy, but 12 of 60 lose SAR 3 million a year; closing them pays back in 17 months"
   Weak: "Store performance overview". Also weak: "We must close 12 stores".
Takeaways: a label of 2 words that names the point, like "Main cause" or "Tested fix" (no slogans), then about 20 words that start with a small letter. Say what happens, from which number to which number, and why. Maximum 3 numbers. Takeaway 1 proves the first part of the title, and so on. Same order as the left side.
   Good: "Hidden loss: the average profit of SAR 0.95 million per store hides 12 stores that each lose SAR 0.25 million"
   Weak: "Low profit: some stores have problems"
Left title: topic, years and unit. No opinion. Good: "Stores before head office cost, 2025 (SAR million)".
Bottom line: for actions, "What to do": one action that starts with a verb, and its value. For reasons, "What it means": what this reason means for the decision, and its number. Footnote: what is not included, or what is our proposal.
Explain a short name (like KPI) the first time, or don't use it. One unit per chart. In a table, write the unit in every row or column name.

Maximum 900 words. For each slide, give me: title | why this slide is here, in 10 words | left side and why | the 3 takeaways | bottom line | source.
Never invent scores, statuses, names or dates to fill a slide. If it is our judgement or our proposal, say so in the footnote.
Rounding: choose one rounding for the main slides, so the parts add up to the total. Exact numbers go in the backups. If the end number is a yearly rate, or a one-time cost is not included, say it in the footnote. If the target is not reached in the first year, put the first-year number on slide 1 or slide 5.
Use the client's own words and units.

Then write only the titles, one under the other, so I can check that they tell a story.
Tell me if X, Y and Z overlap, or if any slide doesn't help answer the question. Then stop and wait.
```

---

## P4. Build the PowerPoint

```text
The story is approved. [WRITE ANY CHANGES HERE]
Biggest risk: [YOUR RISK, HOW YOU MANAGE IT, AND WHEN YOU PAUSE, for example: customers may leave; we test in 10 stores first; we pause if orders fall over 5%]
First 30 days: [YOUR FIRST STEPS, for example: test the price, call the landlords]

Build the PowerPoint now with the attached slide_kit.py. First run `python slide_kit.py`: it prints the guide and every function, so you don't need to read the whole file. Use this order: summary, finding 1, 2, 3, plan, appendix, backup 1, 2, 3. Use the left side, titles and takeaways from the story. If X, Y and Z are reasons, use Deck(..., kind="reasons"). Don't make your own layouts, and don't change the kit's colours, fonts or positions.

Rules:
- Use the same rounding on all main slides, so the parts add up to the total. In the backups, write for example "6.05m, shown as 6".
- On slides 2 to 4, highlight one bar, row or step: the one the title talks about.
- Use red and green only for bad and good. Icons only where the kit puts them, or in "columns".
- Add a note, an arrow or a line to a chart only if the reader needs it to see the point. Maximum one.
- If a text does not fit, cut words. Never make the font smaller.
- Put the unit in every left title. If a target is a yearly rate, or a one-time cost is not included, say it in the footnote.

Before you give me the file:
1. Fix every CHECK warning and TIP that the kit prints in the same round, by changing the words. If a TIP is still there after that, leave it.
2. Turn every slide into an image and look at it. The fonts may look a little different in your image; for text length, trust the kit's CHECK.
3. Check that every number on the slides matches our calculations.
Build, check, correct, check again. Then stop, but never give me a slide with text that overlaps or is cut. Give me the file, and a list of anything you could not fix.
```

---

## P4-B. Only if you can't attach the slide kit

```text
The story is approved. [WRITE ANY CHANGES HERE]
Biggest risk: [YOUR RISK, HOW YOU MANAGE IT, AND WHEN YOU PAUSE]
First 30 days: [YOUR FIRST STEPS]

Build the PowerPoint with python-pptx, 13.33 x 7.5 inches, white background. Titles in Calibri Light, all other text in Calibri. 9 slides: 5 main, "Appendix", 3 backups. Positions are in inches from the left (x) and the top (y).

Colours: navy 0B1B5E (titles, headings, lines), strong blue 2438B0 (the one highlighted bar or number), light blue B4BDF8 (normal bars), dark grey 525252 (total bars), very light blue EEF0FA, text 1A1A1A, grey text 6B6B6B, outline A6A6A6. Red C00000 and green 2A9D5C only for bad and good.

Every slide except 6:
- Section tabs, top left, y 0.06, 0.25 high, 11 pt: Summary, X, Y, Z, Plan. The current tab is navy with white text. The others are light grey F3F3F3 with grey text.
- Title, x 0.85, y 0.55, 11.65 wide, 0.98 high: 28 pt, navy, not bold, maximum 2 lines.
- Left panel, x 0.85 to 9.3, y 1.72 to 5.8: white with a thin grey outline. A centred bold navy heading (14 pt: topic, years, unit) and a navy line under it. Below: the proof.
- Right panel, x 9.45 to 12.5, same height and style. Heading "Key takeaways". 3 bullets, 13 pt: a bold navy label of 2 words, then about 20 words.
- Bottom bar, x 0.85 to 12.5, y 5.93 to 6.53: white, navy outline, round corners, 14 pt. "What to do" in bold, then the action, and its value in bold on the right. If X, Y and Z are reasons, it says "What it means".
- Under it, from y 6.6: numbered footnote and "Source: Case document, Table __; team analysis", 10 pt grey. Slide number on the right.
- A thin band at the very bottom, y 7.28 to 7.5: blue 3A66B7 for the first third, navy for the rest.

Slide 1: on the left, 3 rows for X, Y and Z: what we found | what to do | worth (24 pt strong blue). For reasons: reason | proof | key number. Under them a light blue row: total today, arrow, total after. The bottom bar says "Decision today".
Slides 2 to 4: the left side we chose: a real PowerPoint chart, a table, or a simple process. Chart labels 12 pt, no gridlines, no value axis. For a waterfall, use a stacked column with a hidden base: totals dark grey, changes light blue, the one key bar strong blue. If a bar crosses zero, split it into one part above and one part below zero, with no hidden base. For negative bars, set invertIfNegative to 0.
Slide 5: on the left, a plan with 3 periods and one row for each workstream, with its owner. First steps strong blue, later steps light blue. On the right "Risk and control": biggest risk, how we manage it, when we pause. The bottom bar says "Next step".
Slide 6: white, "Appendix" in navy, 48 pt.
Slides 7 to 9, backups: on the left 2 to 4 equations, for example 3.5 × 2.0m = 7.0m. Numbers 20 pt, the result bold strong blue, and under each number what it is and its source table, 11 pt grey. On the right "Key assumptions". The bottom bar says "If we are wrong".

Same rounding on all main slides. Then turn every slide into an image, fix overlaps and titles on 3 lines, and check every number against our calculations. Build, check, correct once, check again. Then stop: give me the file, and a list of anything you could not fix.
```

---

## P5. My edits

```text
These are my edits. Make all of them in one go, then check the changed slides as images again:
1. [SLIDE NUMBER: WHAT TO CHANGE]
2. [SLIDE NUMBER: WHAT TO CHANGE]
If an edit changes a number, change it on every slide. If an edit makes the story weaker or a number wrong, or if one of my rules doesn't fit the data, tell me in one line. Don't change anything else. Give me the new file.
```

---

## P6. My memory card and talk

```text
Help me present without reading. Use the slides we made, or the PowerPoint I attach. Use only numbers that are on the slides. If you don't know the client's question, take it from the titles and tell me to check it.

Every slide has 3 steps, always in the same order. Choose the flow that fits X, Y and Z on the slides, and name it in one line.

ACTIONS (the question is "what should we do?" or "how?"):
- Slide 1. QUESTION: "The client has asked us how to __." ANSWER: "We recommend that they 1, 2 and 3." RESULT: "This will __."
- Slides 2 to 4. WHAT: "First, they should __." WHY: "Because __" and one fact. WORTH: "This brings __."

REASONS (a yes/no question):
- Slide 1. QUESTION: "The client has asked us if they should __." ANSWER: "Our answer is yes / no, for three reasons: 1, 2 and 3." RESULT: "This will __." For a no, say what it protects or makes possible: "This will keep __ safe."
- Slides 2 to 4. REASON: "First, __." PROOF: "We see this in __" and one number. MEANING: "This means __."

BOTH FLOWS:
- Slide 5. RISK: "The biggest risk is __." CONTROL: "We'd manage it by __." START: "In the first 30 days, we'd __."
- End: "So, we recommend 1, 2 and 3, which will __." Or: "So, our answer is yes / no, because 1, 2 and 3."
- If the client asked both kinds of question, the ANSWER on slide 1 starts with yes or no, and then gives 1, 2 and 3.

Give me these four things, in this order:

A. MEMORY CARD. A table with one row for each of the 5 main slides:
   slide | look at | step 1 | step 2 | step 3 | link to the next slide
   - look at: the one thing on the slide that reminds me, for example "the red bar"
   - steps: start each cell with the name of the step, like "WHAT:", then 6 words maximum
   - bold one keyword per slide. It must also be on the slide. Slides 2 to 4: the short name of X, Y and Z
   - one number per slide, rounded, with its unit, in the step where it belongs
   - link: 8 words maximum, for example "The fee is not enough, so second...". The next slide continues this sentence, so don't say "second" twice

B. TWO SENTENCES I learn word for word, about 15 words each: the QUESTION on slide 1, and the End.

C. MY TALK. Maximum 2 minutes 45 seconds, about 350 words. Simple spoken English, short sentences, no jargon. Don't repeat the slide titles word for word. Put the slide number and the 3 step names before each part, and make the keyword and the number bold. Say the number from the card, and one other number at most, on each slide. Finish each slide with the link.

D. 30-SECOND VERSION: answer, 1, 2 and 3, result, risk, first step.

The card and the talk must use the same keywords, numbers and links.
```

---

## Drill. Learn the talk

For practice days, after P6. In the interview, use it only if you have time left.

```text
Test my memory of the talk. Don't show the memory card or the talk again before the end. Send ONE question per message and wait. I say my answer out loud first, then I type only keywords and numbers. Accept spelling mistakes, short forms, rounded numbers and other words with the same meaning.

Round 1, in order: "Slides 1 to 5: say the 3 steps of each slide out loud. Then type the keyword and the number of each."
Round 2, not in order: 3 questions, one per message. Mix keywords, numbers and what they mean. Use questions like "The partner opens slide 4. What do you say?" or "What is the WHY on slide 3?" or "How do you go from slide 2 to slide 3?"
Round 3, under pressure: "The partner stops you and says: I have 30 seconds. What is your answer?"

After each answer, 2 short lines maximum: say what was right, and give me only the part I missed. Ask everything I got wrong one more time in round 2, as extra questions. Never ask a third time: a point I miss twice is a weak point.
Finish with my 2 weakest points, and one sentence to practise for each. If I write "short", do only round 1.
```

---

## P7. Devil's advocate

```text
Be a tough managing partner at a consulting firm. You have just seen my presentation. Be a devil's advocate: don't be nice, and don't help me before I answer. Ask me 3 hard questions, ONE at a time. Wait for my answer each time.

Question 1: attack my most important number.
Question 2: attack the business logic. Why would this fail in real life?
Question 3: ask for something that is not on my slides.

After each answer, tell me in 2 short lines: what was weak, and a better answer in under 20 seconds. Then ask the next one.
My answers should follow this order: short answer, one number, back to the story. Tell me if I sound defensive.
```

Short on time? Change "3 hard questions" to "1 hard question".

---

## Plan B. If the PowerPoint fails

Use this at minute 35 if you have no file that opens. Then fill in [template.pptx](plugins/consulting-case/skills/consulting-case/assets/template.pptx).

```text
Stop trying to make the file. I will build the slides by hand.

For each of the 8 slides (5 main, 3 backups), give me text I can paste:
- TITLE (maximum 2 lines)
- LEFT: the heading, and every text or number, in the same order as the template
- CHART, if there is one: type, the data as a small table with a label column and a value column, and which bar to make strong blue
- KEY TAKEAWAYS: 3 x label and text
- WHAT TO DO: the action and its value. For reasons, WHAT IT MEANS: the meaning for the decision
- FOOTNOTE and SOURCE

Start with slides 1 to 5. Then give me the 3 backups. No explanations.
```
