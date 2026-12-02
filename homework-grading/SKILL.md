# Grade Handwritten Homework Photos Against an Answer Key

Trigger: Ryan (or the teacher he is helping) sends a student's photographed
handwritten paper plus an electronic answer key and says 批改作业 /
批改 / 改作业 / 批改这张照片. Produce the same photo annotated with red marks, plus a
written grading summary.

## Settled rules (Ryan, 2026-12-02 — defaults he approved)
- Objective questions （选择/填空）: judge the final answer only.
- Calculation / worked problems （计算/解答题）: judge the final result;
  an obvious step error with a right result (or a right method with a
  slipped final number) is "half".
- Half-correct gets the red half-check mark.
- If the answer key carries per-question scores, total the score and draw
  it on the photo; otherwise report counts only (right / half / wrong).
- Never guess an illegible or ambiguous answer: mark it "unsure" with a
  red "?" and list it for the teacher to decide.
- The student's writing is never altered or regenerated. Marks are drawn
  on top of the original photo pixels with annotate.py — never use image
  generation to "redraw" the page.
- Marks are HAND-DRAWN style (Ryan, 2026-12-02, modelled on a real
  teacher-graded photo he provided): a check is one fluid pen stroke —
  steep dip, rounded bottom, long sweeping tail thinning to a point;
  a cross is two quick slightly-bowed slashes. annotate.py jitters every
  mark (tail length, dip depth, rotation, width, size) from the spec's
  "seed", so no two marks look stamped identical. Check tails run LONG
  (Ryan asked for longer tails, 2026-12-02); the cross stays as-is.
  Mark size is Muse's
  call: scale it to the answer's writing — small neat ticks for
  fill-in blanks, larger sweeping ones for worked problems.

## Inputs
- Student photo(s): one photo per page; multiple pages are graded page by
  page. Multiple students: one student at a time, each with their own
  annotated output.
- Answer key: Word / PDF / image / pasted text, ideally numbered. If no
  key is provided, ask for it — do not grade from memory of "standard"
  answers.
- If the photo is badly skewed, cropped mid-question or too dark to read,
  say which questions cannot be read and ask for a straighter retake of
  that page instead of forcing a grade.

## Workflow
1. Parse the answer key into a table: question number -> standard answer
   (and score if given). For a .docx key, read it with python-docx; keep
   units and required forms exactly as the key states them.
2. Read the student photo. For each question, transcribe the handwritten
   answer and note where it sits. Locate each answer's position with
   muse.visual_grounding (format "point", one focused call per page is
   usually enough — ask for every answer location in one call) so marks
   land on the answers, not beside them.
3. Judge each question against the key:
   - Equivalent forms count as correct: 0.5 = 1/2 = 50%, unsimplified
     fractions that reduce to the key, equivalent expressions
     (2(x+1) vs 2x+2), scientific notation equal in value.
   - Physics: a missing or wrong unit is wrong (or half for worked
     problems) when the key includes the unit; numeric tolerance only for
     measurement/reading questions, and state the tolerance used.
   - Sign errors, digit transpositions and wrong values are wrong.
   - Blank / unanswered counts as wrong but is listed as 未作答 in the
     summary, not as an error.
4. Write a marks JSON (0-1000 normalised coordinates, see annotate.py
   header) and run:
   python3 ~/workspace/custom-skills/homework_grading/annotate.py <photo> <marks.json>
   Output defaults to <photo-stem>-已批改.jpg next to the source photo;
   save deliverables under ~/workspace/your_files/ when Ryan asks for the
   files themselves.
5. Verify before delivering: open the annotated image and check every
   mark sits on its own question's answer and matches the judgement.
   A mark on the wrong line is worse than no mark — fix coordinates and
   re-run if any mark is off.
6. Deliver: the annotated photo plus a summary table — question number,
   student's answer (as read), standard answer, verdict — then totals
   and the list of "unsure" questions needing the teacher's call. Keep
   student names out of the summary unless Ryan provided one for this
   paper.

## Limits to state plainly
- Handwriting recognition is reliable on neat writing; rushed cursive,
  pencil-thin strokes and stacked handwritten fractions/roots are where
  misreads happen. That is exactly what the "unsure" route is for.
- One photo with several students' answers mixed together cannot be
  graded as one paper — ask for one student's paper per photo set.
