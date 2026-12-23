const positions = [
  { title: "The past", caption: "What brought you here" },
  { title: "The present", caption: "What asks for attention" },
  { title: "The future", caption: "A direction to consider" },
];

const readingForm = document.querySelector("#reading-form");
const spreadGrid = document.querySelector("#spread-grid");
const interpretation = document.querySelector("#interpretation");
const interpretationText = document.querySelector("#interpretation-text");
const readingActions = document.querySelector("#reading-actions");
const drawButton = document.querySelector("#draw-button");
const deckReminder = document.querySelector("#deck-reminder");
const readingDate = document.querySelector("#reading-date");

let cards = [];
let availableMeaningIds = new Set();
const tarotCsvPath = "__Alchemist's Tarot_ 78-Card Spreadsheet (.xlsx)__.xlsx - All 78 Cards.csv";
const readingStorageKey = "alchemists-eye-reading";

function showError(message) {
  const notice = document.createElement("p");
  notice.className = "form-feedback error";
  notice.setAttribute("role", "alert");
  notice.textContent = message;
  document.querySelector("main").prepend(notice);
}

function imageUrl(path) {
  if (!/^cards\/[A-Za-z0-9._ -]+\.(?:avif|gif|jpe?g|png|webp)$/i.test(path)) {
    throw new Error(`Invalid image path "${path}". Use an image file under cards/.`);
  }
  return new URL(path, import.meta.url).href;
}

function parseCsvRows(text) {
  const rows = [];
  let row = [];
  let field = "";
  let insideQuotes = false;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];
    if (insideQuotes) {
      if (character === '"' && text[index + 1] === '"') {
        field += '"';
        index += 1;
      } else if (character === '"') {
        insideQuotes = false;
      } else {
        field += character;
      }
    } else if (character === '"' && field.length === 0) {
      insideQuotes = true;
    } else if (character === ",") {
      row.push(field);
      field = "";
    } else if (character === "\n" || character === "\r") {
      if (character === "\r" && text[index + 1] === "\n") index += 1;
      row.push(field);
      if (row.some((value) => value.trim())) rows.push(row);
      row = [];
      field = "";
    } else {
      field += character;
    }
  }

  if (insideQuotes) throw new Error("The tarot CSV contains an unclosed quoted field.");
  if (field.length || row.length) {
    row.push(field);
    if (row.some((value) => value.trim())) rows.push(row);
  }
  return rows;
}

function normalizeCardName(name) {
  return name
    .replace(/^(?:\d+|[ivxlcdm]+)\.\s*/i, "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function parseTarotCsv(text) {
  const [headers, ...rows] = parseCsvRows(text.replace(/^\uFEFF/, ""));
  if (!headers || rows.length === 0) throw new Error("The tarot CSV does not contain any card rows.");

  const headerIndexes = new Map(headers.map((header, index) => [header.trim(), index]));
  const requiredHeaders = ["Card Name", "Arcana", "Suit", "Element"];
  for (const header of requiredHeaders) {
    if (!headerIndexes.has(header)) throw new Error(`The tarot CSV is missing its "${header}" column.`);
  }

  const readField = (row, header) => row[headerIndexes.get(header)]?.trim() ?? "";
  const metadata = new Map();
  for (const row of rows) {
    const name = readField(row, "Card Name");
    const key = normalizeCardName(name);
    if (!key) throw new Error("The tarot CSV contains a card without a name.");
    if (metadata.has(key)) throw new Error(`The tarot CSV contains the card "${name}" more than once.`);

    const arcana = readField(row, "Arcana");
    const suit = readField(row, "Suit");
    const element = readField(row, "Element");
    if (!arcana || !element) throw new Error(`The tarot CSV is missing arcana or element data for "${name}".`);

    metadata.set(key, { arcana, suit, element });
  }
  return metadata;
}

function parseCatalog(catalog, tarotMetadata) {
  if (!catalog || !Array.isArray(catalog.cards)) {
    throw new Error("deck.json must contain a cards array.");
  }

  const ids = new Set();
  return catalog.cards.map((card, index) => {
    if (
      !card
      || typeof card.id !== "string"
      || !/^[a-z0-9][a-z0-9-]*$/i.test(card.id)
      || typeof card.name !== "string"
      || !card.name.trim()
      || typeof card.summary !== "string"
      || !card.summary.trim()
      || typeof card.guidance !== "string"
      || !card.guidance.trim()
      || typeof card.image !== "string"
    ) {
      throw new Error(`Card ${index + 1} needs an id, name, summary, guidance, and image path.`);
    }

    if (ids.has(card.id)) {
      throw new Error(`The card id "${card.id}" is used more than once.`);
    }
    ids.add(card.id);

    const tarotDetails = tarotMetadata.get(normalizeCardName(card.name));
    if (!tarotDetails) throw new Error(`The tarot CSV has no matching row for "${card.name}".`);

    return {
      id: card.id,
      name: card.name.trim(),
      summary: card.summary.trim(),
      guidance: card.guidance.trim(),
      image: imageUrl(card.image),
      ...tarotDetails,
    };
  }).sort((left, right) => left.name.localeCompare(right.name));
}

function parseCardMeaningFile(payload, card) {
  if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
    throw new Error(`Meanings for "${card.name}" must be a JSON object.`);
  }
  if (payload.cardId !== card.id) {
    throw new Error(`The meanings file for "${card.name}" must use cardId "${card.id}".`);
  }

  const meanings = {};
  for (const orientation of ["upright", "reversed"]) {
    const source = payload[orientation];
    if (source === undefined) continue;
    if (!source || typeof source !== "object" || Array.isArray(source)) {
      throw new Error(`The "${orientation}" meaning for "${card.name}" must be an object.`);
    }

    const entry = {};
    for (const field of ["summary", "guidance", "keywords", "possibleMeanings", "meaning"]) {
      const value = source[field];
      if (value === undefined || value === null || value === "") continue;
      if (typeof value !== "string") {
        throw new Error(`The "${field}" field for "${card.name}" (${orientation}) must be text.`);
      }
      entry[field] = value.trim();
    }
    meanings[orientation] = entry;
  }

  const readTextList = (field) => {
    const value = payload[field];
    if (value === undefined) return [];
    if (!Array.isArray(value) || value.some((item) => typeof item !== "string")) {
      throw new Error(`The "${field}" field for "${card.name}" must be an array of text.`);
    }
    return value.map((item) => item.trim()).filter(Boolean);
  };

  return {
    ...card,
    meanings,
    practicalGuidance: readTextList("practicalGuidance"),
    reflectionQuestions: readTextList("reflectionQuestions"),
  };
}

function parseMeaningIndex(payload, catalogCards) {
  if (!payload || typeof payload !== "object" || !Array.isArray(payload.cardIds)) {
    throw new Error("meanings/index.json must contain a cardIds array.");
  }

  const catalogIds = new Set(catalogCards.map((card) => card.id));
  const meaningIds = new Set();
  for (const id of payload.cardIds) {
    if (typeof id !== "string" || !/^[a-z0-9][a-z0-9-]*$/i.test(id)) {
      throw new Error(`The meanings index contains an invalid card id "${id}".`);
    }
    if (!catalogIds.has(id)) throw new Error(`The meanings index references unknown card id "${id}".`);
    if (meaningIds.has(id)) throw new Error(`The meanings index lists card id "${id}" more than once.`);
    meaningIds.add(id);
  }
  return meaningIds;
}

async function loadCardMeaning(card) {
  if (!availableMeaningIds.has(card.id)) return card;
  const path = `./meanings/${card.id}.json`;
  const response = await fetch(new URL(path, import.meta.url));
  if (!response.ok) throw new Error(`Could not load ${path} (HTTP ${response.status}).`);
  return parseCardMeaningFile(await response.json(), card);
}

function updateDeckStatus() {
  const count = cards.length;
  drawButton.disabled = count < 3;
  deckReminder.textContent =
    count === 0
      ? "No cards are available for a reading yet."
      : count < 3
        ? "At least 3 cards are needed to draw."
        : "Ready when you are.";
}

function formatReadingDate(dateString) {
  return new Intl.DateTimeFormat(undefined, {
    month: "short",
    day: "numeric",
    year: "numeric",
  }).format(new Date(dateString));
}

async function loadCards() {
  try {
    const [deckResponse, csvResponse, meaningsResponse] = await Promise.all([
      fetch(new URL("./deck.json", import.meta.url)),
      fetch(new URL(tarotCsvPath, import.meta.url)),
      fetch(new URL("./meanings/index.json", import.meta.url)),
    ]);
    if (!deckResponse.ok) throw new Error(`Could not load deck.json (HTTP ${deckResponse.status}).`);
    if (!csvResponse.ok) throw new Error(`Could not load the tarot CSV (HTTP ${csvResponse.status}).`);
    if (!meaningsResponse.ok) throw new Error(`Could not load meanings/index.json (HTTP ${meaningsResponse.status}).`);

    const [catalog, csvText, meaningsIndex] = await Promise.all([
      deckResponse.json(),
      csvResponse.text(),
      meaningsResponse.json(),
    ]);
    const catalogCards = parseCatalog(catalog, parseTarotCsv(csvText));
    availableMeaningIds = parseMeaningIndex(meaningsIndex, catalogCards);
    cards = catalogCards;
    updateDeckStatus();
    await restoreReading();
  } catch (error) {
    showError(`The cards could not be loaded: ${error.message}`);
    drawButton.disabled = true;
    deckReminder.textContent = "The cards are unavailable right now.";
  }

  async function restoreReading() {
    if (window.location.hash !== "#reading") return;

    let savedReading;
    try {
      savedReading = JSON.parse(sessionStorage.getItem(readingStorageKey) ?? "null");
    } catch (error) {
      showError(`The saved reading could not be restored: ${error.message}`);
      return;
    }
    if (
      !savedReading
      || !Array.isArray(savedReading.cards)
      || savedReading.cards.length !== 3
      || !Array.isArray(savedReading.interpretation)
      || typeof savedReading.question !== "string"
      || typeof savedReading.drawnAt !== "string"
    ) {
      return;
    }

    const cardsById = new Map(cards.map((card) => [card.id, card]));
    const selection = [];
    for (const savedCard of savedReading.cards) {
      const card = cardsById.get(savedCard.id);
      if (!card || !["upright", "reversed"].includes(savedCard.orientation)) return;
      selection.push({ ...card, orientation: savedCard.orientation });
    }

    try {
      const detailedCards = await Promise.all(selection.map(loadCardMeaning));
      renderSpread(detailedCards);
      interpretationText.replaceChildren(...savedReading.interpretation.map((text) => {
        const paragraph = document.createElement("p");
        paragraph.textContent = text;
        return paragraph;
      }));
      interpretation.hidden = false;
      readingActions.hidden = false;
      readingDate.textContent = formatReadingDate(savedReading.drawnAt);
    } catch (error) {
      showError(`The saved card details could not be restored: ${error.message}`);
    }
  }
}

function getZodiacSign(dateString) {
  if (!dateString) return "";
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateString)) return "";

  const date = new Date(`${dateString}T00:00:00.000Z`);
  if (Number.isNaN(date.getTime()) || date.toISOString().slice(0, 10) !== dateString) return "";

  const [, monthText, dayText] = dateString.split("-");
  const monthDay = Number(monthText) * 100 + Number(dayText);
  const boundaries = [
    [120, "Aquarius"],
    [219, "Pisces"],
    [321, "Aries"],
    [420, "Taurus"],
    [521, "Gemini"],
    [621, "Cancer"],
    [723, "Leo"],
    [823, "Virgo"],
    [923, "Libra"],
    [1023, "Scorpio"],
    [1122, "Sagittarius"],
    [1222, "Capricorn"],
  ];

  let sign = "Capricorn";
  for (const [start, name] of boundaries) {
    if (monthDay < start) break;
    sign = name;
  }
  return sign;
}

function shuffle(items) {
  const shuffled = [...items];
  for (let index = shuffled.length - 1; index > 0; index -= 1) {
    const swapIndex = Math.floor(Math.random() * (index + 1));
    [shuffled[index], shuffled[swapIndex]] = [shuffled[swapIndex], shuffled[index]];
  }
  return shuffled;
}

function renderSpread(selection) {
  spreadGrid.replaceChildren();

  selection.forEach((card, index) => {
    const slot = document.createElement("article");
    slot.className = "spread-slot";
    const image = document.createElement("img");
    image.className = "reading-card-image";
    image.src = card.image;
    const isReversed = card.orientation === "reversed";
    if (isReversed) image.classList.add("is-reversed");
    image.alt = `${card.name}, ${isReversed ? "reversed" : "upright"}`;

    const orientation = document.createElement("p");
    orientation.className = `orientation-label${isReversed ? " is-reversed" : ""}`;
    orientation.textContent = isReversed ? "Reversed" : "Upright";
    const label = document.createElement("p");
    label.className = "position-label";
    label.textContent = `${String(index + 1).padStart(2, "0")} · ${positions[index].title}`;
    const caption = document.createElement("p");
    caption.className = "position-caption";
    caption.textContent = positions[index].caption;
    const name = document.createElement("h3");
    name.className = "reading-card-name";
    name.textContent = `${card.name}${isReversed ? " · Reversed" : ""}`;
    slot.append(image, orientation, label, caption, name);
    spreadGrid.append(slot);
  });
}

const suitThemes = {
  Cups: "feelings, relationships, and emotional renewal",
  Pentacles: "resources, daily work, and the foundations you are building",
  Swords: "thought, communication, and the choices that need clarity",
  Wands: "creative energy, courage, and the momentum behind your plans",
};

function cardNameWithOrientation(card) {
  return `${card.name}${card.orientation === "reversed" ? " (reversed)" : ""}`;
}

function lowercaseFirst(text) {
  return `${text.charAt(0).toLowerCase()}${text.slice(1)}`;
}

function cardSummary(card) {
  const uploaded = card.meanings?.[card.orientation]?.summary;
  if (uploaded?.trim()) return uploaded.trim();
  if (card.orientation !== "reversed") return card.summary;
  return `The reversed position may make this theme feel delayed, turned inward, or in need of rebalancing: ${lowercaseFirst(card.summary)}`;
}

function describeCardTheme(card) {
  let description;
  if (card.arcana === "Major") {
    description = "As a Major Arcana card, it points to a broader life lesson or turning point rather than only a passing detail.";
  } else {
    const theme = suitThemes[card.suit] ?? "the everyday choices and experiences taking shape around you";
    description = `Its ${card.suit} suit, associated here with ${card.element.toLowerCase()}, places that message in the realm of ${theme}.`;
  }
  if (card.orientation === "reversed") {
    description += " Reversed, that theme may be asking for a more inward or balanced approach.";
  }
  return description;
}

function buildInterpretation(selection, question, intention, birthday) {
  const [past, present, future] = selection;
  const sign = getZodiacSign(birthday);
  const majorCount = selection.filter((card) => card.arcana === "Major").length;
  const suitCounts = new Map();
  for (const card of selection) {
    if (card.suit) suitCounts.set(card.suit, (suitCounts.get(card.suit) ?? 0) + 1);
  }
  const repeatedSuit = [...suitCounts.entries()].find(([, count]) => count > 1);
  const questionFocus = question ? `For your question, “${question},” ` : "For your question, ";
  const reversedCards = selection.filter((card) => card.orientation === "reversed");

  let pattern;
  if (repeatedSuit) {
    const [suit, count] = repeatedSuit;
    pattern = `The repeated presence of ${count} ${suit} cards makes ${suit.toLowerCase()} themes a continuing thread. This puts extra emphasis on ${suitThemes[suit] ?? "this part of life"}.`;
  } else if (majorCount > 1) {
    pattern = `With ${majorCount} Major Arcana cards, this spread emphasizes a larger transition or lesson. The smaller choices still matter, but they may be part of a more meaningful change in direction.`;
  } else if (majorCount === 1) {
    const majorCard = selection.find((card) => card.arcana === "Major");
    pattern = `${majorCard.name} brings a broader life lesson into a spread otherwise grounded in everyday circumstances. Let that larger perspective inform the practical choices the other cards describe.`;
  } else {
    pattern = "All three cards belong to the Minor Arcana, placing the emphasis on lived experience and choices you can work with directly. Their different suits show which parts of life are meeting this question.";
  }

  const reflection = [
    `${questionFocus}the past position opens with ${cardNameWithOrientation(past)}: ${cardSummary(past)} This may point to an experience or lesson that shaped how you arrived here. ${describeCardTheme(past)}`,
    `In the present, ${cardNameWithOrientation(present)} brings attention to what is active now. ${cardSummary(present)} ${describeCardTheme(present)} From there, ${cardNameWithOrientation(future)} suggests a direction to consider rather than a fixed outcome: ${cardSummary(future)} Let the movement between these cards help you choose what to carry forward and what to approach differently.`,
    `${pattern}${reversedCards.length
      ? ` ${reversedCards.map(cardNameWithOrientation).join(", ")} ${reversedCards.length === 1 ? "appears" : "appear"} reversed, inviting you to consider where a theme may be turned inward, delayed, or ready for rebalancing.`
      : " All three cards are upright, so their themes can be considered directly."}${intention ? ` Let your intention to “${intention}” guide one small, considered action.` : " Choose one grounded next step that feels aligned with what you want to build."}${sign ? ` Your ${sign} perspective can be one personal lens for considering the reading.` : ""}`,
    `Taken together, ${cardNameWithOrientation(past)} establishes the starting point with ${cardSummary(past).toLowerCase()} That context meets the present challenge of ${cardNameWithOrientation(present)}: ${cardSummary(present)} The future card, ${cardNameWithOrientation(future)}, shows how the two themes could develop if you respond to the present with care. The connection between all three suggests carrying forward what the past has taught you, making a deliberate choice now, and letting the future remain open to your own influence.`,
  ];
  return reflection;
}

readingForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  if (cards.length < 3) return;

  const formData = new FormData(readingForm);
  const question = String(formData.get("question") ?? "").trim();
  const intention = String(formData.get("intention") ?? "").trim();
  const birthday = String(formData.get("birthday") ?? "");
  if (!question) return;

  const selection = shuffle(cards).slice(0, 3).map((card) => ({
    ...card,
    orientation: Math.random() < 0.5 ? "reversed" : "upright",
  }));
  drawButton.disabled = true;
  readingActions.hidden = true;
  deckReminder.textContent = "Gathering your card meanings…";
  try {
    const cardsWithMeanings = await Promise.all(selection.map(loadCardMeaning));
    renderSpread(cardsWithMeanings);
    const reading = buildInterpretation(cardsWithMeanings, question, intention, birthday);
    interpretationText.replaceChildren(...reading.map((paragraphText) => {
      const paragraph = document.createElement("p");
      paragraph.textContent = paragraphText;
      return paragraph;
    }));
    const drawnAt = new Date().toISOString();
    let detailsAvailable = true;
    try {
      sessionStorage.setItem(readingStorageKey, JSON.stringify({
        cards: cardsWithMeanings.map(({
          id,
          name,
          image,
          orientation,
          meanings,
          practicalGuidance,
          reflectionQuestions,
        }) => ({
          id,
          name,
          image,
          orientation,
          meanings,
          practicalGuidance,
          reflectionQuestions,
        })),
        interpretation: reading,
        question,
        intention,
        birthday,
        drawnAt,
      }));
    } catch (error) {
      detailsAvailable = false;
      showError(`The reading is ready, but card details could not be saved for this tab: ${error.message}`);
    }
    interpretation.hidden = false;
    readingActions.hidden = !detailsAvailable;
    readingDate.textContent = formatReadingDate(drawnAt);
    deckReminder.textContent = "Ready when you are.";
  } catch (error) {
    showError(`The selected card meanings could not be loaded: ${error.message}`);
    deckReminder.textContent = "The reading could not be completed.";
  } finally {
    drawButton.disabled = cards.length < 3;
  }
});

loadCards();
