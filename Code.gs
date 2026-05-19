/**
 * Canvas Classic Quiz Formatter for Google Docs.
 *
 * Paste this file into a bound Google Apps Script project for a Google Doc.
 * It reformats supported Canvas Classic Quiz questions for the external QTI
 * builder format used by the course development team.
 */

const QUIZ_FORMATTER_CONFIG = {
  defaultPoints: '1',
  supportedTypes: ['MC', 'MA', 'TF', 'E'],
  reviewHighlightColor: '#fff2cc',
  reviewWarningColor: '#cc0000',
  missingCorrectAnswerMessage: '!!!!Please add an asterisk to indicate the correct answer for this question!!!!',
  reviewSectionTitle: 'Quiz Formatter Review Notes',
};

function onOpen() {
  DocumentApp.getUi()
    .createMenu('Quiz Formatter')
    .addItem('Format Canvas Classic Quiz', 'formatCanvasClassicQuiz')
    .addToUi();
}

function formatCanvasClassicQuiz() {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();
  const rawParagraphs = readBodyParagraphs_(body);
  const result = formatQuizParagraphs_(rawParagraphs, QUIZ_FORMATTER_CONFIG);

  rewriteDocument_(body, result.lines);

  doc.saveAndClose();

  DocumentApp.getUi().alert(
    'Quiz formatting complete',
    [
      `${result.questions.length} question(s) formatted.`,
      `${result.warningCount} inline warning(s) added.`,
      'Warnings appear directly under the relevant question.',
    ].join('\n'),
    DocumentApp.getUi().ButtonSet.OK
  );
}

function readBodyParagraphs_(body) {
  const paragraphs = [];

  for (let i = 0; i < body.getNumChildren(); i++) {
    const child = body.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      paragraphs.push({
        text: '',
        sourceIndex: i,
        elementType: String(child.getType()),
      });
      continue;
    }

    const paragraph = child.asParagraph();
    paragraphs.push({
      text: paragraph.getText(),
      heading: String(paragraph.getHeading()),
      sourceIndex: i,
      elementType: 'PARAGRAPH',
    });
  }

  return paragraphs;
}

function formatQuizParagraphs_(rawParagraphs, config) {
  const lines = flattenParagraphs_(rawParagraphs);
  const parsed = parseQuestions_(lines, config);
  const output = [];
  let warningCount = 0;

  parsed.globalWarnings.forEach((warning) => {
    output.push(warningLine_(warning));
    warningCount++;
  });

  if (parsed.globalWarnings.length && parsed.questions.length) {
    output.push('');
  }

  parsed.questions.forEach((question, index) => {
    if (index > 0) output.push('');
    output.push(`Points: ${question.points || config.defaultPoints}`);
    if (question.type === 'MA') output.push('Type: MA');
    if (question.type === 'E') output.push('Type: E');
    output.push(`${index + 1}) ${question.prompt}`);

    question.choices.forEach((choice, choiceIndex) => {
      const letter = String.fromCharCode(97 + choiceIndex);
      const prefix = question.correctLetters.indexOf(choice.letter) !== -1 ? '*' : '';
      output.push(`${prefix}${letter}) ${choice.text}`);
    });

    question.inlineWarnings.forEach((warning) => {
      output.push(warningLine_(warning));
      warningCount++;
    });
  });

  return {
    lines: output,
    questions: parsed.questions,
    globalWarnings: parsed.globalWarnings,
    warningCount,
  };
}

function flattenParagraphs_(rawParagraphs) {
  const lines = [];
  let ignoreRest = false;

  rawParagraphs.forEach((paragraph) => {
    if (ignoreRest) return;

    splitEmbeddedLines_(paragraph.text).forEach((line) => {
      if (ignoreRest) return;

      const trimmed = normalizeLine_(line);
      if (trimmed === QUIZ_FORMATTER_CONFIG.reviewSectionTitle) {
        ignoreRest = true;
        return;
      }

      if (trimmed) {
        splitChoiceRuns_(trimmed).forEach((logicalLine) => {
          lines.push({
            text: logicalLine,
            sourceIndex: paragraph.sourceIndex,
          });
        });
      }
    });
  });

  return lines;
}

function splitChoiceRuns_(text) {
  const normalized = normalizeLine_(text);
  const firstChoice = /^(\*?\s*[a-z][\).])\s*/i.exec(normalized);
  if (!firstChoice) return [normalized];

  const markerPattern = /(?:^|\s)(\*?\s*[a-z][\).])\s*/gi;
  const markers = [];
  let match;

  while ((match = markerPattern.exec(normalized)) !== null) {
    markers.push({
      index: match.index + match[0].indexOf(match[1]),
      marker: match[1].replace(/\s+/g, ''),
    });
  }

  if (markers.length <= 1) return [normalized];

  return markers.map((marker, index) => {
    const next = markers[index + 1];
    const choiceTextStart = marker.index + marker.marker.length;
    const choiceTextEnd = next ? next.index : normalized.length;
    return normalizeLine_(`${marker.marker} ${normalized.slice(choiceTextStart, choiceTextEnd)}`);
  });
}

function splitEmbeddedLines_(text) {
  return String(text || '')
    .replace(/\u000b/g, '\n')
    .replace(/\r/g, '\n')
    .split(/\n+/);
}

function normalizeLine_(text) {
  return String(text || '')
    .replace(/\u00a0/g, ' ')
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/\s+/g, ' ')
    .trim();
}

function parseQuestions_(lines, config) {
  const questions = [];
  const globalWarnings = [];
  let current = null;
  let pendingPoints = null;

  for (let lineIndex = 0; lineIndex < lines.length; lineIndex++) {
    const line = lines[lineIndex];
    const text = line.text;
    const points = parsePointsLine_(text);
    const type = parseTypeLine_(text);
    const uiNoise = parseCanvasUiNoiseLine_(text);
    const metadata = parseMetadataLine_(text);
    const questionHeading = parseQuestionHeading_(text);
    const canvasReviewHeading = parseCanvasReviewHeading_(text);
    const canvasPrompt = parseCanvasIdPrompt_(text);
    const numberedPrompt = parseNumberedPrompt_(text);
    const choice = parseChoiceLine_(text);
    const answerKey = parseAnswerKeyLine_(text);
    const unlabeledChoice = parseUnlabeledChoice_(text, current);

    if (uiNoise) {
      continue;
    }

    if (metadata) {
      continue;
    }

    if (points) {
      if (current && !current.points) {
        current.points = points;
      } else {
        pendingPoints = points;
      }
      continue;
    }

    if (type) {
      if (!current) current = createQuestion_();
      current.type = type;
      continue;
    }

    if (questionHeading) {
      if (current && hasQuestionContent_(current)) {
        finalizeQuestion_(current, questions, globalWarnings, config);
      }
      current = createQuestion_();
      current.points = pendingPoints || null;
      current.displayNumber = questionHeading.number;
      pendingPoints = null;
      continue;
    }

    if (canvasReviewHeading) {
      if (current && hasQuestionContent_(current)) {
        finalizeQuestion_(current, questions, globalWarnings, config);
      }
      current = createQuestion_();
      current.points = canvasReviewHeading.points || pendingPoints || null;
      current.displayNumber = canvasReviewHeading.number;
      current.sourceStyle = 'canvasReview';
      pendingPoints = null;
      continue;
    }

    if (canvasPrompt) {
      if (current && hasQuestionContent_(current)) {
        finalizeQuestion_(current, questions, globalWarnings, config);
      }
      current = createQuestion_();
      current.points = pendingPoints || null;
      current.sourceStyle = 'canvasId';
      current.sourceId = canvasPrompt.id;
      current.displayNumber = canvasPrompt.id;
      pendingPoints = null;
      current.prompt = canvasPrompt.prompt;
      continue;
    }

    if (numberedPrompt) {
      if (current && hasQuestionContent_(current)) {
        finalizeQuestion_(current, questions, globalWarnings, config);
      }
      current = createQuestion_();
      current.points = pendingPoints || null;
      pendingPoints = null;
      current.prompt = numberedPrompt.prompt;
      current.displayNumber = numberedPrompt.number;
      continue;
    }

    if (choice) {
      if (!current) current = createQuestion_();
      current.choices.push(choice);
      continue;
    }

    if (current && isUnlabeledChoiceQuestion_(current) && current.prompt && looksExtraneous_(text)) {
      appendQuestionWarning_(current, `!!!!Please review this possible extraneous text: ${text}!!!!`);
      continue;
    }

    if (unlabeledChoice) {
      current.choices.push(unlabeledChoice);
      continue;
    }

    if (answerKey) {
      if (!current) {
        globalWarnings.push(`!!!!Answer key found before any question: ${text}!!!!`);
        continue;
      }
      current.answerKeys = current.answerKeys.concat(answerKey);
      continue;
    }

    if (current && !current.prompt) {
      current.prompt = text;
      continue;
    }

    if (current && isUnlabeledChoiceQuestion_(current) && current.prompt && current.choices.length === 0) {
      if (shouldAppendCanvasPromptContinuation_(current, text)) {
        current.prompt = `${current.prompt} ${text}`;
      } else {
        current.choices.push(makeUnlabeledChoice_(text, current.choices.length));
      }
      continue;
    }

    if (current && current.prompt && current.choices.length === 0 && !looksExtraneous_(text)) {
      current.prompt = `${current.prompt} ${text}`;
      continue;
    }

    if (current && hasQuestionContent_(current)) {
      appendQuestionWarning_(current, `!!!!Please review this possible extraneous text: ${text}!!!!`);
      finalizeQuestion_(current, questions, globalWarnings, config);
      current = null;
    } else {
      globalWarnings.push(`!!!!Please review this text that could not be attached to a question: ${text}!!!!`);
    }
  }

  if (current && hasQuestionContent_(current)) {
    finalizeQuestion_(current, questions, globalWarnings, config);
  }

  return { questions, globalWarnings };
}

function createQuestion_() {
  return {
    prompt: '',
    points: null,
    type: null,
    choices: [],
    answerKeys: [],
    correctLetters: [],
    inlineWarnings: [],
    sourceStyle: null,
    sourceId: null,
    displayNumber: null,
  };
}

function hasQuestionContent_(question) {
  return Boolean(question.prompt || question.choices.length || question.answerKeys.length || question.type);
}

function parsePointsLine_(text) {
  const match = /^points\s*:\s*(\d+(?:\.\d+)?)\s*$/i.exec(text);
  return match ? match[1] : null;
}

function parseTypeLine_(text) {
  const match = /^type\s*:\s*(MA|E)\s*$/i.exec(text);
  return match ? match[1].toUpperCase() : null;
}

function parseMetadataLine_(text) {
  return (
    /^reading\s+quiz\b/i.test(text) ||
    /^quiz\s+title\s*:/i.test(text) ||
    /^total\s+points\s*:/i.test(text) ||
    /^instructions\s*:?\s*$/i.test(text) ||
    /^-+\s*questions\s*-+$/i.test(text) ||
    /^\d+(?:\.\d+)?\s+.*\b(quiz|midterm|exam|test|chapter|chapters)\b/i.test(text)
  );
}

function parseCanvasUiNoiseLine_(text) {
  return (
    /^flag\s+question\s*:\s*question\s+\d+\s*$/i.test(text) ||
    /^group\s+of\s+answer\s+choices\s*$/i.test(text)
  );
}

function parseQuestionHeading_(text) {
  const match = /^question\s+(\d+)\s*$/i.exec(text);
  return match ? { number: match[1] } : null;
}

function parseCanvasReviewHeading_(text) {
  let match = /^question\s+(\d+)\s+(\d+(?:\.\d+)?)\s*pts?$/i.exec(text);
  if (match) return { number: match[1], points: match[2] };

  match = /^question\s+(\d{2,})\s*pts?$/i.exec(text);
  if (match) {
    const compact = match[1];
    return {
      number: compact.slice(0, -1),
      points: compact.slice(-1),
    };
  }

  return null;
}

function parseCanvasIdPrompt_(text) {
  const match = /^(\d{5,})\.\s+(.+)$/i.exec(text);
  return match ? { id: match[1], prompt: match[2].trim() } : null;
}

function parseNumberedPrompt_(text) {
  const match = /^(\d+)[).]\s+(.+)$/i.exec(text);
  return match ? { number: match[1], prompt: match[2].trim() } : null;
}

function parseChoiceLine_(text) {
  const match = /^(\*?)\s*([a-z])[\).]\s*(.+)$/i.exec(text);
  if (!match) return null;
  return {
    letter: match[2].toUpperCase(),
    text: match[3].trim(),
    markedCorrect: match[1] === '*',
  };
}

function parseAnswerKeyLine_(text) {
  const match = /^(?:correct\s+)?answers?\s*:\s*(.+)$/i.exec(text);
  if (!match) return null;

  return match[1]
    .split(/[,;/]|\band\b/i)
    .map((part) => part.trim().replace(/[^a-z]/gi, '').toUpperCase())
    .filter(Boolean);
}

function parseUnlabeledChoice_(text, current) {
  if (!current || !isUnlabeledChoiceQuestion_(current) || !current.prompt) return null;
  if (current.choices.length === 0 && shouldAppendCanvasPromptContinuation_(current, text)) return null;
  return makeUnlabeledChoice_(text, current.choices.length);
}

function isUnlabeledChoiceQuestion_(question) {
  return question.sourceStyle === 'canvasId' || question.sourceStyle === 'canvasReview';
}

function makeUnlabeledChoice_(text, choiceIndex) {
  const markedCorrect = /^\s*\*/.test(text);
  const cleanText = normalizeLine_(text.replace(/^\s*\*\s*/, ''));
  return {
    letter: String.fromCharCode(65 + choiceIndex),
    text: cleanText,
    markedCorrect,
  };
}

function shouldAppendCanvasPromptContinuation_(question, text) {
  const trimmed = normalizeLine_(text);
  if (!trimmed) return false;
  if (/^\*/.test(trimmed)) return false;
  if (/[?:]$/.test(question.prompt)) return false;
  if (/\b(be|on|in|of|to|that|which|when|with|and|or|not|may|the|a|an)$/i.test(question.prompt)) {
    return true;
  }
  if (/^\d+(?:\.\d+)?$/.test(trimmed)) return false;
  if (/^[a-z]/.test(trimmed)) return false;
  if (/^(true|false)$/i.test(trimmed)) return false;
  if (/^options?\s+/i.test(trimmed)) return false;
  return /[?:]$/.test(trimmed);
}

function finalizeQuestion_(question, questions, reviewItems, config) {
  question.correctLetters = inferCorrectLetters_(question);
  question.type = inferType_(question);

  validateQuestion_(question, reviewItems, config);

  if (!question.points) question.points = config.defaultPoints;
  questions.push(question);
}

function inferCorrectLetters_(question) {
  const marked = question.choices
    .filter((choice) => choice.markedCorrect)
    .map((choice) => choice.letter);

  return unique_(marked.concat(question.answerKeys));
}

function inferType_(question) {
  if (question.type) return question.type;
  if (question.choices.length === 0) return 'E';

  const choiceTexts = question.choices.map((choice) => choice.text.toLowerCase());
  if (
    question.choices.length === 2 &&
    choiceTexts.indexOf('true') !== -1 &&
    choiceTexts.indexOf('false') !== -1
  ) {
    return 'TF';
  }

  return question.correctLetters.length > 1 ? 'MA' : 'MC';
}

function validateQuestion_(question, reviewItems, config) {
  if (config.supportedTypes.indexOf(question.type) === -1) {
    appendQuestionWarning_(question, `!!!!Unsupported question type: ${question.type}!!!!`);
  }

  if (!question.prompt) {
    appendQuestionWarning_(question, '!!!!This question is missing prompt text!!!!');
  }

  if (question.type !== 'E' && question.choices.length === 0) {
    appendQuestionWarning_(question, '!!!!This question is missing answer choices!!!!');
  }

  if (question.type !== 'E' && question.correctLetters.length === 0) {
    question.inlineWarnings.push(config.missingCorrectAnswerMessage);
  }

  question.correctLetters.forEach((letter) => {
    if (!question.choices.some((choice) => choice.letter === letter)) {
      appendQuestionWarning_(question, `!!!!Answer key references choice ${letter}, but that choice was not found!!!!`);
    }
  });
}

function appendQuestionWarning_(question, message) {
  if (question.inlineWarnings.indexOf(message) === -1) {
    question.inlineWarnings.push(message);
  }
}

function looksExtraneous_(text) {
  return /^[A-Z][A-Z\s.-]{2,}$/.test(text);
}

function unique_(values) {
  const seen = {};
  const result = [];
  values.forEach((value) => {
    if (!seen[value]) {
      seen[value] = true;
      result.push(value);
    }
  });
  return result;
}

function warningLine_(message) {
  return {
    text: message,
    redWarning: true,
  };
}

function rewriteDocument_(body, lines) {
  body.clear();
  lines.forEach((line) => {
    if (typeof line === 'string') {
      body.appendParagraph(line);
      return;
    }

    const paragraph = body.appendParagraph(line.text);
    if (line.redWarning && line.text) {
      paragraph.editAsText().setForegroundColor(
        0,
        line.text.length - 1,
        QUIZ_FORMATTER_CONFIG.reviewWarningColor
      );
    }
  });
}

