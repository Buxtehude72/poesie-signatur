/*
 * Poesie-Signatur – Kernlogik
 * ---------------------------------------------------------------
 * Diese Datei wird an drei Stellen verwendet:
 *  1. Outlook (klassisch, Windows) lädt sie direkt als JavaScript-Runtime
 *     für die ereignisbasierte Aktivierung (OnNewMessageCompose).
 *  2. commands.html lädt sie für Outlook im Web, das neue Outlook und Mac.
 *  3. taskpane.html und editor.html laden sie für Vorschau und Einfügen.
 *
 * Bewusst in ES5 geschrieben (var, function), weil die JavaScript-only-
 * Runtime von Outlook für Windows moderne Syntax nicht überall unterstützt.
 * Kein DOM-Zugriff in diesem File!
 */

/* ------------------------------------------------------------------
 * KONFIGURATION – hier deine Supabase-Daten eintragen
 * (Supabase → Project Settings → API).  Der "Publishable key" (früher
 * "anon key") ist öffentlich gedacht: Schreibrechte regelt allein die
 * Datenbank über Row Level Security (siehe supabase/schema.sql).
 * Leer lassen = Add-in nutzt nur die eingebauten Gedichte.
 * ------------------------------------------------------------------ */
var POESIE_CONFIG = {
  supabaseUrl: "https://cocgbalntrbwoezuzfta.supabase.co",          // z. B. "https://abcdefgh.supabase.co"
  supabaseKey: "sb_publishable_0zbz4oKzuNRFZNebqKOVzQ_I4okuKS5",          // z. B. "sb_publishable_..." oder der anon key
  requestTimeoutMs: 4000
};

/* ------------------------------------------------------------------
 * Eingebaute Reserve-Gedichte
 * Werden verwendet, wenn die Datenbank nicht konfiguriert oder nicht
 * erreichbar ist.  Dieselben Gedichte werden mit supabase/seed.sql als
 * Startbestand in die Datenbank geladen.
 * Felder: title, author, year, epoch, text  (author/year/epoch dürfen null sein)
 * ------------------------------------------------------------------ */
var POEMS = [
  {
    title: "Wanderers Nachtlied (Ein Gleiches)",
    author: "Johann Wolfgang von Goethe",
    year: "1780",
    epoch: "Sturm und Drang",
    text:
      "Über allen Gipfeln\nIst Ruh,\nIn allen Wipfeln\nSpürest du\nKaum einen Hauch;\n" +
      "Die Vögelein schweigen im Walde.\nWarte nur, balde\nRuhest du auch."
  },
  {
    title: "Wünschelrute",
    author: "Joseph von Eichendorff",
    year: "1835",
    epoch: "Romantik",
    text:
      "Schläft ein Lied in allen Dingen,\nDie da träumen fort und fort,\n" +
      "Und die Welt hebt an zu singen,\nTriffst du nur das Zauberwort."
  },
  {
    title: "Ich lebe mein Leben in wachsenden Ringen",
    author: "Rainer Maria Rilke",
    year: "1899",
    epoch: "Moderne",
    text:
      "Ich lebe mein Leben in wachsenden Ringen,\ndie sich über die Dinge ziehn.\n" +
      "Ich werde den letzten vielleicht nicht vollbringen,\naber versuchen will ich ihn.\n\n" +
      "Ich kreise um Gott, um den uralten Turm,\nund ich kreise jahrtausendelang;\n" +
      "und ich weiß noch nicht: bin ich ein Falke, ein Sturm\noder ein großer Gesang."
  },
  {
    title: "Ein Winterabend",
    author: "Georg Trakl",
    year: "1913",
    epoch: "Expressionismus",
    text:
      "Wenn der Schnee ans Fenster fällt,\nLang die Abendglocke läutet,\n" +
      "Vielen ist der Tisch bereitet\nUnd das Haus ist wohlbestellt.\n\n" +
      "Mancher auf der Wanderschaft\nKommt ans Tor auf dunklen Pfaden.\n" +
      "Golden blüht der Baum der Gnaden\nAus der Erde kühlem Saft.\n\n" +
      "Wanderer tritt still herein;\nSchmerz versteinerte die Schwelle.\n" +
      "Da erglänzt in reiner Helle\nAuf dem Tische Brot und Wein."
  },
  {
    title: "Er ist's",
    author: "Eduard Mörike",
    year: "1829",
    epoch: "Biedermeier",
    text:
      "Frühling lässt sein blaues Band\nWieder flattern durch die Lüfte;\n" +
      "Süße, wohlbekannte Düfte\nStreifen ahnungsvoll das Land.\n" +
      "Veilchen träumen schon,\nWollen balde kommen.\n" +
      "– Horch, von fern ein leiser Harfenton!\nFrühling, ja du bist's!\nDich hab ich vernommen!"
  },
  {
    title: "Das ästhetische Wiesel",
    author: "Christian Morgenstern",
    year: "1905",
    epoch: "Jahrhundertwende",
    text:
      "Ein Wiesel\nsaß auf einem Kiesel\ninmitten Bachgeriesel.\n\n" +
      "Wisst ihr\nweshalb?\n\n" +
      "Das Mondkalb\nverriet es mir\nim Stillen:\n\n" +
      "Das raffinier-\nte Tier\ntat's um des Reimes willen."
  },
  {
    title: "Mondnacht",
    author: "Joseph von Eichendorff",
    year: "1837",
    epoch: "Romantik",
    text:
      "Es war, als hätt der Himmel\nDie Erde still geküsst,\n" +
      "Dass sie im Blütenschimmer\nVon ihm nun träumen müsst.\n\n" +
      "Die Luft ging durch die Felder,\nDie Ähren wogten sacht,\n" +
      "Es rauschten leis die Wälder,\nSo sternklar war die Nacht.\n\n" +
      "Und meine Seele spannte\nWeit ihre Flügel aus,\n" +
      "Flog durch die stillen Lande,\nAls flöge sie nach Haus."
  },
  {
    title: "Dû bist mîn",
    author: null,
    year: null,
    epoch: "Mittelalter (12. Jh.)",
    text:
      "Dû bist mîn, ich bin dîn.\ndes solt dû gewis sîn.\n" +
      "dû bist beslozzen\nin mînem herzen,\n" +
      "verlorn ist daz slüzzelîn:\ndû muost immer drinne sîn."
  },
  {
    title: "Gefunden",
    author: "Johann Wolfgang von Goethe",
    year: "1813",
    epoch: "Weimarer Klassik",
    text:
      "Ich ging im Walde\nSo für mich hin,\nUnd nichts zu suchen,\nDas war mein Sinn.\n\n" +
      "Im Schatten sah ich\nEin Blümchen stehn,\nWie Sterne leuchtend,\nWie Äuglein schön.\n\n" +
      "Ich wollt es brechen,\nDa sagt es fein:\nSoll ich zum Welken\nGebrochen sein?\n\n" +
      "Ich grub's mit allen\nDen Würzlein aus,\nZum Garten trug ich's\nAm hübschen Haus.\n\n" +
      "Und pflanzt es wieder\nAm stillen Ort;\nNun zweigt es immer\nUnd blüht so fort."
  },
  {
    title: "Septembermorgen",
    author: "Eduard Mörike",
    year: "1827",
    epoch: "Biedermeier",
    text:
      "Im Nebel ruhet noch die Welt,\nNoch träumen Wald und Wiesen:\n" +
      "Bald siehst du, wenn der Schleier fällt,\nDen blauen Himmel unverstellt,\n" +
      "Herbstkräftig die gedämpfte Welt\nIn warmem Golde fließen."
  },
  {
    title: "Ein Fichtenbaum steht einsam",
    author: "Heinrich Heine",
    year: "1827",
    epoch: "Romantik",
    text:
      "Ein Fichtenbaum steht einsam\nIm Norden auf kahler Höh.\n" +
      "Ihn schläfert; mit weißer Decke\nUmhüllen ihn Eis und Schnee.\n\n" +
      "Er träumt von einer Palme,\nDie, fern im Morgenland,\n" +
      "Einsam und schweigend trauert\nAuf brennender Felsenwand."
  },
  {
    title: "Herbsttag",
    author: "Rainer Maria Rilke",
    year: "1902",
    epoch: "Moderne",
    text:
      "Herr: es ist Zeit. Der Sommer war sehr groß.\nLeg deinen Schatten auf die Sonnenuhren,\n" +
      "und auf den Fluren lass die Winde los.\n\n" +
      "Befiehl den letzten Früchten voll zu sein;\ngib ihnen noch zwei südlichere Tage,\n" +
      "dränge sie zur Vollendung hin und jage\ndie letzte Süße in den schweren Wein.\n\n" +
      "Wer jetzt kein Haus hat, baut sich keines mehr.\nWer jetzt allein ist, wird es lange bleiben,\n" +
      "wird wachen, lesen, lange Briefe schreiben\nund wird in den Alleen hin und her\n" +
      "unruhig wandern, wenn die Blätter treiben."
  },
  {
    title: "Hälfte des Lebens",
    author: "Friedrich Hölderlin",
    year: "1804",
    epoch: "Zwischen Klassik und Romantik",
    text:
      "Mit gelben Birnen hänget\nUnd voll mit wilden Rosen\nDas Land in den See,\n" +
      "Ihr holden Schwäne,\nUnd trunken von Küssen\nTunkt ihr das Haupt\n" +
      "Ins heilignüchterne Wasser.\n\n" +
      "Weh mir, wo nehm ich, wenn\nEs Winter ist, die Blumen, und wo\n" +
      "Den Sonnenschein,\nUnd Schatten der Erde?\nDie Mauern stehn\n" +
      "Sprachlos und kalt, im Winde\nKlirren die Fahnen."
  },
  {
    title: "Leise zieht durch mein Gemüt",
    author: "Heinrich Heine",
    year: "1831",
    epoch: "Vormärz",
    text:
      "Leise zieht durch mein Gemüt\nLiebliches Geläute.\n" +
      "Klinge, kleines Frühlingslied,\nKling hinaus ins Weite.\n\n" +
      "Kling hinaus, bis an das Haus,\nWo die Blumen sprießen.\n" +
      "Wenn du eine Rose schaust,\nSag, ich lass sie grüßen."
  },
  {
    title: "Die Stadt",
    author: "Theodor Storm",
    year: "1852",
    epoch: "Poetischer Realismus",
    text:
      "Am grauen Strand, am grauen Meer\nUnd seitab liegt die Stadt;\n" +
      "Der Nebel drückt die Dächer schwer,\nUnd durch die Stille braust das Meer\n" +
      "Eintönig um die Stadt.\n\n" +
      "Es rauscht kein Wald, es schlägt im Mai\nKein Vogel ohn Unterlass;\n" +
      "Die Wandergans mit hartem Schrei\nNur fliegt in Herbstesnacht vorbei,\n" +
      "Am Strande weht das Gras.\n\n" +
      "Doch hängt mein ganzes Herz an dir,\nDu graue Stadt am Meer;\n" +
      "Der Jugend Zauber für und für\nRuht lächelnd doch auf dir, auf dir,\n" +
      "Du graue Stadt am Meer."
  },
  {
    title: "Es ist alles eitel",
    author: "Andreas Gryphius",
    year: "1637",
    epoch: "Barock",
    text:
      "Du siehst, wohin du siehst, nur Eitelkeit auf Erden.\nWas dieser heute baut, reißt jener morgen ein;\n" +
      "Wo jetzund Städte stehn, wird eine Wiese sein,\nAuf der ein Schäferskind wird spielen mit den Herden;\n\n" +
      "Was jetzund prächtig blüht, soll bald zertreten werden;\nWas jetzt so pocht und trotzt, ist morgen Asch und Bein;\n" +
      "Nichts ist, das ewig sei, kein Erz, kein Marmorstein.\nJetzt lacht das Glück uns an, bald donnern die Beschwerden.\n\n" +
      "Der hohen Taten Ruhm muss wie ein Traum vergehn.\nSoll denn das Spiel der Zeit, der leichte Mensch, bestehn?\n" +
      "Ach! was ist alles dies, was wir für köstlich achten,\n\n" +
      "Als schlechte Nichtigkeit, als Schatten, Staub und Wind;\nAls eine Wiesenblum, die man nicht wiederfind't.\n" +
      "Noch will, was ewig ist, kein einzig Mensch betrachten."
  },
  {
    title: "Wanderers Nachtlied",
    author: "Johann Wolfgang von Goethe",
    year: "1776",
    epoch: "Sturm und Drang",
    text:
      "Der du von dem Himmel bist,\nAlles Leid und Schmerzen stillest,\n" +
      "Den, der doppelt elend ist,\nDoppelt mit Erquickung füllest,\n" +
      "Ach, ich bin des Treibens müde!\nWas soll all der Schmerz und Lust?\n" +
      "Süßer Friede,\nKomm, ach komm in meine Brust!"
  }
];

/* ------------------------------------------------------------------
 * Wochenrotation
 * Zählt die Wochen seit Montag, 5. Januar 1970 (lokale Zeit).
 * Dadurch wechselt das Gedicht jeden Montag um 00:00 Uhr und die
 * Reihenfolge läuft auch über Jahreswechsel sauber weiter.
 * ------------------------------------------------------------------ */
var SETTINGS_KEY = "poesieSignatur";

function getWeekCounter(date) {
  var d = date ? new Date(date.getTime()) : new Date();
  var localMidnightUtc = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate());
  var firstMonday = Date.UTC(1970, 0, 5);
  return Math.floor((localMidnightUtc - firstMonday) / (7 * 24 * 60 * 60 * 1000));
}

function getIsoWeek(date) {
  var d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  var day = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - day);
  var yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return Math.ceil(((d - yearStart) / 86400000 + 1) / 7);
}

var WEEK_MS = 7 * 24 * 60 * 60 * 1000;
var CACHE_KEY = "poesieCache";

/* Montag 00:00 UTC der Woche Nr. "week" */
function weekStartMs(week) {
  return Date.UTC(1970, 0, 5) + week * WEEK_MS;
}

/*
 * Wählt das Gedicht einer Woche aus einer Liste.
 * Es zählen nur Gedichte, die VOR dem Montag dieser Woche erfasst wurden.
 * So bleibt das Gedicht der laufenden Woche stabil – auch wenn jemand
 * mitten in der Woche neue Gedichte einträgt – und alle Nutzer:innen
 * sehen in derselben Woche dasselbe Gedicht.
 */
function selectPoem(list, week, shift) {
  var cutoff = weekStartMs(week);
  var eligible = [];
  for (var i = 0; i < list.length; i++) {
    var p = list[i];
    if (!p.created_at || Date.parse(p.created_at) < cutoff) eligible.push(p);
  }
  if (!eligible.length) eligible = list.length ? list : POEMS;
  eligible = interleaveLanguages(eligible);
  var n = eligible.length;
  return eligible[(((week + (shift || 0)) % n) + n) % n];
}

/*
 * Mischt mehrere Sprachen gleichmässig, statt sie nacheinander abzuarbeiten.
 * Jedes Gedicht bekommt eine Position zwischen 0 und 1 innerhalb seiner
 * Sprache ((i + 0.5) / Anzahl); danach wird nach dieser Position sortiert.
 * Beispiel 17 deutsche + 5 französische Gedichte: alle 3–4 Wochen ein
 * französisches, nie mehrere Wochen am Stück dieselbe Sprache, wenn es
 * sich vermeiden lässt.  Eine einzelne Sprache bleibt unverändert.
 */
var LANGUAGE_ORDER = ["de", "fr", "en", "it", "ar"];
function interleaveLanguages(list) {
  var groups = {}, langs = [], i;
  for (i = 0; i < list.length; i++) {
    var l = list[i].language || "de";
    if (!groups[l]) { groups[l] = []; langs.push(l); }
    groups[l].push(list[i]);
  }
  if (langs.length < 2) return list;
  var items = [];
  for (var k = 0; k < langs.length; k++) {
    var g = groups[langs[k]];
    var rank = LANGUAGE_ORDER.indexOf(langs[k]);
    if (rank === -1) rank = LANGUAGE_ORDER.length;
    for (i = 0; i < g.length; i++) items.push({ p: g[i], pos: (i + 0.5) / g.length, rank: rank });
  }
  items.sort(function (a, b) { return a.pos - b.pos || a.rank - b.rank; });
  var out = [];
  for (i = 0; i < items.length; i++) out.push(items[i].p);
  return out;
}

function getShift() {
  return parseInt(loadSettings().offset, 10) || 0;
}

/* ------------------------------------------------------------------
 * Sprachen: "de", "fr", "en".  Jede Person wählt in der Seitenleiste,
 * welche Sprachen in ihrer Signatur vorkommen dürfen.
 * ------------------------------------------------------------------ */
var LANGUAGES = { de: "Deutsch", fr: "Français", en: "English", it: "Italiano", ar: "العربية" };
var RTL_LANGUAGES = { ar: true };

/* Übersetzungen: pro Gedicht optional auf Deutsch, Englisch, Französisch */
var TRANSLATION_LANGUAGES = { de: "Übersetzung", en: "Translation", fr: "Traduction" };

/*
 * Eine Übersetzung ist entweder ein Text oder ein Objekt
 * { text, author, epoch }: author = Name in lateinischer Schrift,
 * epoch = Epoche in der Übersetzungssprache.
 */
function normalizeTranslation(v) {
  if (!v) return null;
  if (typeof v === "string") v = { text: v };
  var text = String(v.text || "").replace(/\s+$/, "");
  if (!text) return null;
  return { text: text, author: v.author || null, epoch: v.epoch || null };
}

/* Übersetzung in der gewünschten Sprache, sonst null */
function pickTranslation(poem, s) {
  var lang = s.translationLang;
  if (!lang || !TRANSLATION_LANGUAGES[lang] || lang === poem.language) return null;
  var tr = normalizeTranslation(poem.translations && poem.translations[lang]);
  if (!tr) return null;
  tr.lang = lang;
  return tr;
}

/* Angaben unter der Übersetzung: Name (lateinisch) · Jahr · Epoche (übersetzt) */
function translationMetaLine(poem, tr) {
  if (!tr.author && !tr.epoch) return "";
  var parts = [];
  if (tr.author) parts.push(tr.author);
  if (poem.year) parts.push(poem.year);
  if (tr.epoch) parts.push(tr.epoch);
  return parts.join(" · ");
}

function getLanguages(settings) {
  var langs = (settings || loadSettings()).languages;
  var out = [];
  if (langs && langs.length) {
    for (var i = 0; i < langs.length; i++) if (LANGUAGES[langs[i]]) out.push(langs[i]);
  }
  return out.length ? out : ["de"];
}

/* Gedichte der gewählten Sprachen; gibt es keine, alle (damit nie leer) */
function filterLanguages(list, langs) {
  langs = langs || getLanguages();
  var out = [];
  for (var i = 0; i < list.length; i++) {
    if (langs.indexOf(list[i].language || "de") !== -1) out.push(list[i]);
  }
  return out.length ? out : list;
}

/* Synchron, für Vorschau: list weglassen = eingebaute Gedichte */
function getPoemForDate(date, offset, list, langs) {
  return selectPoem(filterLanguages(list || POEMS, langs), getWeekCounter(date) + (offset || 0), getShift());
}

/* ------------------------------------------------------------------
 * Datenbankzugriff (Supabase REST, nur lesend, ohne Login)
 * ------------------------------------------------------------------ */
function isDatabaseConfigured() {
  return !!(POESIE_CONFIG.supabaseUrl && POESIE_CONFIG.supabaseKey);
}

function fetchPoemList(callback) {
  if (!isDatabaseConfigured() || typeof XMLHttpRequest === "undefined") {
    callback(null);
    return;
  }
  var done = false;
  function finish(list) {
    if (done) return;
    done = true;
    callback(list);
  }
  try {
    var url = POESIE_CONFIG.supabaseUrl.replace(/\/$/, "") +
      "/rest/v1/poems?select=id,title,author,year,epoch,text,language,translations,created_at&active=eq.true&order=id.asc";
    var xhr = new XMLHttpRequest();
    xhr.open("GET", url, true);
    xhr.setRequestHeader("apikey", POESIE_CONFIG.supabaseKey);
    xhr.setRequestHeader("Accept", "application/json");
    xhr.timeout = POESIE_CONFIG.requestTimeoutMs;
    xhr.onload = function () {
      if (xhr.status >= 200 && xhr.status < 300) {
        try {
          var list = JSON.parse(xhr.responseText);
          finish(list && list.length ? list : null);
        } catch (e) { finish(null); }
      } else {
        finish(null);
      }
    };
    xhr.onerror = function () { finish(null); };
    xhr.ontimeout = function () { finish(null); };
    xhr.send();
    setTimeout(function () { finish(null); }, POESIE_CONFIG.requestTimeoutMs + 500);
  } catch (e) {
    finish(null);
  }
}

/*
 * Liefert das Gedicht der aktuellen Woche.
 * Reihenfolge: Wochen-Cache → Datenbank → eingebaute Gedichte.
 * Die Datenbank wird so pro Person höchstens einmal pro Woche abgefragt.
 * callback(poem, source)  source = "cache" | "db" | "builtin"
 */
function getCurrentPoem(callback, forceRefresh) {
  var week = getWeekCounter(new Date());
  var shift = getShift();
  var langs = getLanguages();
  var langKey = langs.join(",");
  var cache = null;
  try { cache = Office.context.roamingSettings.get(CACHE_KEY); } catch (e) { /* keine Settings */ }

  if (!forceRefresh && isDatabaseConfigured() && cache && cache.v === 2 && cache.week === week && cache.shift === shift && cache.langs === langKey && cache.poem) {
    callback(cache.poem, "cache");
    return;
  }

  fetchPoemList(function (list) {
    if (list) {
      var poem = selectPoem(filterLanguages(list, langs), week, shift);
      try {
        Office.context.roamingSettings.set(CACHE_KEY, { v: 2, week: week, shift: shift, langs: langKey, poem: poem });
        Office.context.roamingSettings.saveAsync(function () {});
      } catch (e) { /* Cache ist optional */ }
      callback(poem, "db");
    } else {
      callback(selectPoem(filterLanguages(POEMS, langs), week, shift), "builtin");
    }
  });
}

/* ------------------------------------------------------------------
 * Einstellungen (werden in den Roaming-Settings des Postfachs gespeichert
 * und sind damit auf allen Geräten verfügbar)
 * ------------------------------------------------------------------ */
var DEFAULT_SETTINGS = {
  greeting: "Freundliche Grüsse",
  name: "",
  position: "",
  company: "",
  phone: "",
  website: "",
  disableOutlookSignature: true,
  poemPosition: "below", // "below" | "above"
  languages: ["de"],      // Auswahl aus "de", "fr", "en", "it", "ar"
  translationLang: "de",  // Übersetzung zeigen: "de" | "en" | "fr" | "" (keine)
  offset: 0
};

function loadSettings() {
  var s = {};
  var k;
  for (k in DEFAULT_SETTINGS) {
    if (DEFAULT_SETTINGS.hasOwnProperty(k)) s[k] = DEFAULT_SETTINGS[k];
  }
  try {
    var stored = Office.context.roamingSettings.get(SETTINGS_KEY);
    if (stored) {
      for (k in stored) {
        if (stored.hasOwnProperty(k)) s[k] = stored[k];
      }
    }
  } catch (e) {
    /* Außerhalb von Outlook (z. B. lokale Vorschau) gibt es keine Settings */
  }
  return s;
}

function saveSettings(settings, callback) {
  Office.context.roamingSettings.set(SETTINGS_KEY, settings);
  Office.context.roamingSettings.saveAsync(function (result) {
    if (callback) callback(result.status === Office.AsyncResultStatus.Succeeded, result.error);
  });
}

/* ------------------------------------------------------------------
 * Signatur bauen
 * ------------------------------------------------------------------ */
function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function poemMetaLine(poem) {
  var parts = [];
  parts.push(poem.author ? poem.author : "Unbekannte:r Verfasser:in");
  if (poem.year) parts.push(poem.year);
  if (poem.epoch) parts.push(poem.epoch);
  return parts.join(" · ");
}

function buildContactLines(s) {
  var lines = [];
  if (s.name) lines.push({ text: s.name, strong: true });
  if (s.position) lines.push({ text: s.position });
  if (s.company) lines.push({ text: s.company });
  if (s.phone) lines.push({ text: s.phone });
  if (s.website) lines.push({ text: s.website, link: true });
  return lines;
}

function buildSignatureHtml(poem, s) {
  var font = "font-family:Georgia,'Times New Roman',serif;";
  var contact = "";
  var lines = buildContactLines(s);
  var i;

  if (s.greeting) {
    contact += '<p style="margin:0 0 8px 0;font-family:Segoe UI,Arial,sans-serif;font-size:10pt;">' +
      escapeHtml(s.greeting) + "</p>";
  }
  if (lines.length) {
    contact += '<p style="margin:0;font-family:Segoe UI,Arial,sans-serif;font-size:10pt;line-height:1.4;">';
    for (i = 0; i < lines.length; i++) {
      var t = escapeHtml(lines[i].text);
      if (lines[i].strong) t = "<strong>" + t + "</strong>";
      if (lines[i].link) {
        var href = /^https?:\/\//i.test(lines[i].text) ? lines[i].text : "https://" + lines[i].text;
        t = '<a href="' + escapeHtml(href) + '" style="color:#555;">' + t + "</a>";
      }
      contact += t + (i < lines.length - 1 ? "<br>" : "");
    }
    contact += "</p>";
  }

  var rtl = RTL_LANGUAGES[poem.language];
  var box = rtl
    ? '<div dir="rtl" style="margin:14px 0;padding:8px 12px 8px 0;border-right:2px solid #c9b48a;text-align:right;color:#555;'
    : '<div style="margin:14px 0;padding:8px 0 8px 12px;border-left:2px solid #c9b48a;color:#555;';
  var tr = pickTranslation(poem, s);
  var trMeta = tr ? translationMetaLine(poem, tr) : "";
  var translationHtml = !tr ? "" :
    '<div dir="ltr" style="margin:10px 0 0 0;' + (rtl ? "text-align:right;" : "") + '">' +
    '<p style="margin:0;font-size:9pt;line-height:1.5;color:#777;">' +
    '<span style="font-size:8pt;letter-spacing:.04em;text-transform:uppercase;color:#a8894f;">' +
    TRANSLATION_LANGUAGES[tr.lang] + "</span><br>" +
    escapeHtml(tr.text).replace(/\n/g, "<br>") + "</p>" +
    (trMeta ? '<p style="margin:4px 0 0 0;font-size:8.5pt;color:#888;">— ' + escapeHtml(trMeta) + "</p>" : "") +
    "</div>";
  var poemHtml =
    box + font + '">' +
    '<p style="margin:0 0 6px 0;font-size:10.5pt;font-weight:bold;color:#444;">' + escapeHtml(poem.title) + "</p>" +
    '<p style="margin:0;font-size:10pt;font-style:' + (rtl ? "normal" : "italic") + ';line-height:1.6;">' +
    escapeHtml(poem.text).replace(/\n/g, "<br>") + "</p>" +
    '<p style="margin:6px 0 0 0;font-size:8.5pt;color:#888;">' + (rtl ? "" : "— ") + escapeHtml(poemMetaLine(poem)) + "</p>" +
    translationHtml +
    "</div>";

  var body = s.poemPosition === "above" ? poemHtml + contact : contact + poemHtml;
  return '<div id="poesie-signatur"><br>' + body + "</div>";
}

function buildSignatureText(poem, s) {
  var out = [""];
  var contact = [];
  if (s.greeting) contact.push(s.greeting, "");
  var lines = buildContactLines(s);
  for (var i = 0; i < lines.length; i++) contact.push(lines[i].text);

  var poemLines = ["", "~ " + poem.title + " ~", poem.text, "— " + poemMetaLine(poem)];
  var tr = pickTranslation(poem, s);
  if (tr) {
    poemLines.push("", "[" + TRANSLATION_LANGUAGES[tr.lang] + "]", tr.text);
    var trMeta = translationMetaLine(poem, tr);
    if (trMeta) poemLines.push("— " + trMeta);
  }
  if (s.poemPosition === "above") out = out.concat(poemLines, [""], contact);
  else out = out.concat(contact, poemLines);
  return out.join("\n");
}

/* ------------------------------------------------------------------
 * Signatur ins aktuelle Element einsetzen
 * ------------------------------------------------------------------ */
function insertSignature(item, callback) {
  getCurrentPoem(function (poem) {
    insertSignatureWithPoem(item, poem, callback);
  });
}

function insertSignatureWithPoem(item, poem, callback) {
  var s = loadSettings();

  function apply(isHtml) {
    var sig = isHtml ? buildSignatureHtml(poem, s) : buildSignatureText(poem, s);
    var coercion = isHtml ? Office.CoercionType.Html : Office.CoercionType.Text;
    item.body.setSignatureAsync(sig, { coercionType: coercion }, function (res) {
      if (callback) callback(res.status === Office.AsyncResultStatus.Succeeded, res.error, poem);
    });
  }

  function proceed() {
    item.body.getTypeAsync(function (res) {
      var isHtml = res.status !== Office.AsyncResultStatus.Succeeded || res.value === Office.CoercionType.Html;
      apply(isHtml);
    });
  }

  if (s.disableOutlookSignature && item.disableClientSignatureAsync) {
    item.disableClientSignatureAsync(function () { proceed(); });
  } else {
    proceed();
  }
}

/* ------------------------------------------------------------------
 * Event-Handler für die automatische Aktivierung
 * ------------------------------------------------------------------ */
function onNewMessageComposeHandler(event) {
  insertSignature(Office.context.mailbox.item, function () {
    event.completed();
  });
}

function onNewAppointmentComposeHandler(event) {
  insertSignature(Office.context.mailbox.item, function () {
    event.completed();
  });
}

/* Handler bei Outlook registrieren (nur in der Event-Runtime nötig) */
try {
  if (typeof Office !== "undefined" && Office.actions && Office.actions.associate) {
    Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
    Office.actions.associate("onNewAppointmentComposeHandler", onNewAppointmentComposeHandler);
  }
} catch (e) {
  /* In der Taskpane ignorierbar */
}
