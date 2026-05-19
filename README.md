# Canvas Classic Quiz Formatter

This folder contains a Google Apps Script helper for cleaning up Google Docs
quiz drafts before they are sent to a QTI-building tool for Canvas Classic
Quizzes.

## Supported Question Types

- Multiple Choice
- Multiple Answer
- True/False
- Essay

## Formatting Rules Applied

The script rewrites clear quiz content into this pattern:

```text
Points: 1
1) Question text
a) Answer choice
*b) Correct answer choice
c) Answer choice
d) Answer choice
```

It preserves existing point values, including decimal values such as
`Points: 0.5`. If a question has no points line, it adds `Points: 1`.

For multiple-answer questions, it adds `Type: MA`. For essay questions, it adds
`Type: E`.

The script also recognizes Canvas-export-like quiz blocks such as:

```text
4960009. A peak moment in the modern civil rights movement occurred with the March on
Washington in what year?
1954
1960
*1963
1968
```

It removes the Canvas-style ID, joins obvious wrapped question text, generates
answer labels by order, and preserves inline asterisks as correct-answer markers.
Quiz-level metadata such as `Quiz Title:`, `Total Points:`, `Instructions:`,
and `--- Questions ---` is omitted from the formatted quiz.

It also recognizes copied Canvas quiz-review blocks such as:

```text
Flag question: Question 7
Question 7 1 pts
What is a continental margin?
Group of answer choices
The boundary between two tectonic plates
The region of transition from land to deep seafloor
```

The Canvas UI lines are omitted, the `1 pts` value becomes `Points: 1`, and
unlabeled answer choices are labeled by order. If no correct answer is marked,
the script adds a red inline warning directly under the question:

```text
!!!!Please add an asterisk to indicate the correct answer for this question!!!!
```

## Ambiguous Content

Google Apps Script cannot reliably create true Google Docs suggested edits.
Instead, ambiguous content is flagged with red inline warnings directly under
the relevant question whenever possible. The user should review and remove those
warnings before copying the quiz into the QTI-building tool.

## How To Use

1. Open the Google Doc that contains the quiz draft.
2. Open Extensions > Apps Script.
3. Paste `Code.gs` into the script editor.
4. Save the script and reload the Google Doc.
5. Use Quiz Formatter > Format Canvas Classic Quiz.

Google Docs revision history can be used to recover the original document if the
result is not what the user wanted.
