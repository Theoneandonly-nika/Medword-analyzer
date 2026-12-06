#!/usr/bin/env python3
#
# file: extract_words.py
#
# revision history:
#
# 20261017 (NE): initial version
# 20261017 (NE): several columns, matching, derived words, custom terms,
#                acronym flags (see earlier history)
# 20261017 (NE): write a corrected copy of the excel file. Only the cells of
#                the columns in COLUMN_LETTERS are edited, and only words that
#                were matched as "closest" (typos) are replaced. All other
#                columns, sheets and the macros are kept as they are. The
#                original file is never changed.
#
# This script reads columns Q (diagnosis) and R (medications) of an Excel
# file, splits every cell into words, and looks each distinct word up in a
# medical dictionary and a list of common english words. Words that are
# rare and have a single clear closest dictionary word are treated as
# typos and replaced in the cell. Everything else (exact, english, derived,
# acronym, no match) is left untouched. It writes:
#   - data_corrected.xlsm : the workbook with the corrected cells
#   - matches.txt         : one line per word, as before
#   - changes.txt         : every replacement made, for review
#------------------------------------------------------------------------------

import importlib.resources
import os
import re
import sys
import urllib.request
from collections import Counter

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from rapidfuzz import process
from rapidfuzz.distance import JaroWinkler
from rapidfuzz.distance import Levenshtein

# set the path of the input excel file (change this to your file)
EXCEL_PATH = "data.xlsm"

# set the letters of the columns to read AND edit (Q is diagnosis, R is medications)
COLUMN_LETTERS = ["Q", "R"]

# set the first data row (2 skips a header row, use 1 if there is no header)
FIRST_ROW = 2

# set the path of the medical dictionary (downloaded if it is missing)
DICT_PATH = "medical_dictionary.txt"

# set the address the medical word list is downloaded from if it is missing
DICT_URL = ("https://raw.githubusercontent.com/glutanimate/"
            "wordlist-medicalterms-en/master/wordlist.txt")

# set the minimum frequency for an english word to be trusted
ENGLISH_MIN_COUNT = 100000

# set the most often a word may occur and still get a closest-match suggestion
FUZZY_MAX_COUNT = 5

# set the path of an optional file of extra accepted words (one per line)
CUSTOM_PATH = "custom_terms.txt"

# set the prefixes that can be added to a known word
PREFIXES = ("un", "non", "re", "pre", "post", "anti", "dis")

# set the suffixes that can be added to a known word
SUFFIXES = ("ness", "ly", "ing", "ed", "es", "s", "ity", "less", "ful", "ment")

# set the shortest known word that a derived word may be built from
MIN_STEM = 4

# set how many times a word must be written in capitals to count as an acronym
UPPER_MIN_COUNT = 2

# set the longest word (in letters) that is treated as a possible acronym in capitals
MAX_ACRONYM_LEN = 6

# set the longest word (in letters) that is flagged as a possible acronym when frequent
SHORT_LEN = 5

# set the shortest word (in letters) the doubled-letter rule may correct
DOUBLE_MIN_LEN = 5

# set whether frequent no-match words are also replaced by their nearest word
APPLY_NEAREST = False

# set whether short words (possible acronyms like ptsd) are excluded from that
# replacement, because their nearest word is often wrong (ptsd -> pts)
SKIP_SHORT_NEAREST = True

# set the paths of the output files
OUTPUT_PATH = "correction_matches.txt"
CHANGES_PATH = "changes.txt"
WORD_CHANGES_PATH = "word_changes.txt"

# build the path of the corrected excel file (same extension as the input)
BASE, EXT = os.path.splitext(EXCEL_PATH)
CORRECTED_PATH = BASE + "_corrected" + EXT

# compile the pattern that finds words (letters, digits, hyphens, apostrophes)
WORD_RE = re.compile(r"[\w'-]+")

# compile the pattern that separates terms in a cell (kept by the capture group)
TERM_SPLIT_RE = re.compile(r"([,;|\n]+)")


def ensure_dictionary(path, url):
    """download the medical word list if it is missing"""
    if os.path.exists(path):
        return True
    try:
        print("downloading medical word list to %s ..." % path)
        urllib.request.urlretrieve(url, path)
        return True
    except OSError as err:
        print("warning: could not download the word list: %s" % err)
        if os.path.exists(path):
            os.remove(path)
        return False


def load_dictionary_words(path):
    """load the lowercase words of a file into a set"""
    with open(path, "r", encoding="utf-8") as fp:
        return {w for line in fp for w in WORD_RE.findall(line.lower())}


def load_english_words():
    """load the common english words and their counts"""
    path = str(importlib.resources.files("symspellpy").joinpath(
        "frequency_dictionary_en_82_765.txt"))
    words = {}
    with open(path, "r", encoding="utf-8") as fp:
        for line in fp:
            parts = line.split()
            if len(parts) == 2 and int(parts[1]) >= ENGLISH_MIN_COUNT:
                words[parts[0]] = int(parts[1])
    return words


def max_edits(word):
    """number of edits allowed for a word of this length"""
    if len(word) < 4:
        return 0
    if len(word) < 6:
        return 1
    if len(word) < 10:
        return 2
    return 3


def medical_like(word, dictionary):
    """true for a medical word or its plural"""
    if word in dictionary:
        return True
    if word.endswith("ies") and word[:-3] + "y" in dictionary:
        return True
    if word.endswith("es") and word[:-2] in dictionary:
        return True
    if word.endswith("s") and word[:-1] in dictionary:
        return True
    return False


def collapse_double(word, dictionary, english):
    """if removing one letter of a doubled pair gives a known word, return it (leftt -> left)"""
    for i in range(1, len(word)):
        if word[i] == word[i - 1]:
            fixed = word[:i] + word[i + 1:]
            if fixed in dictionary or fixed in english:
                return fixed
    return None


def derived_stem(word, dictionary, english):
    """find a known word that this word is built from (prefix/suffix)"""
    for pre in ("",) + PREFIXES:
        if not word.startswith(pre):
            continue
        rest = word[len(pre):]
        for suf in ("",) + SUFFIXES:
            if not rest.endswith(suf):
                continue
            if not pre and not suf:
                continue
            stem = rest[:len(rest) - len(suf)]
            # y + ness, ly or ful is a common misspelling (dizzyness)
            if stem.endswith("y") and suf in ("ness", "ly", "ful"):
                continue
            if len(stem) >= MIN_STEM and (stem in dictionary or stem in english):
                return stem
    return None


def no_match(word, count, nearest):
    """build the result for a word with no match"""
    if count <= FUZZY_MAX_COUNT:
        return None, "NO MATCH"
    kind = ("short word, possibly an acronym"
            if word.isalpha() and len(word) <= SHORT_LEN else "word")
    if nearest:
        return None, "NO MATCH (frequent %s, nearest word: %s)" % (kind, nearest)
    return None, "NO MATCH (frequent %s)" % kind


def find_match(word, count, is_acronym, dictionary, english, choices):
    """find the dictionary word a word matches"""
    if word in dictionary:
        return word, "exact"
    if word in english:
        return word, "english"
    if "-" in word and all(p in dictionary or p in english
                           for p in word.split("-") if p):
        return word, "exact, all parts"

    # a hyphenated word is fixed part by part (leftt-sided -> left-sided)
    if "-" in word:
        fixed_parts = []
        for part in word.split("-"):
            if not part:
                fixed_parts.append("")
                continue
            part_match, _ = find_match(part, count, False, dictionary, english, choices)
            if part_match is None:
                fixed_parts = None
                break
            fixed_parts.append(part_match)
        if fixed_parts is not None:
            joined = "-".join(fixed_parts)
            if joined != word:
                return joined, "closest, hyphen parts"

    stem = derived_stem(word, dictionary, english)
    if stem:
        return word, "derived, stem: %s" % stem
    if is_acronym:
        return word, "acronym, seen in capitals"

    # a doubled-letter typo (leftt) is fixed at any frequency, because repeating
    # a letter is a typing slip and frequent typos come from copy-paste
    if len(word) >= DOUBLE_MIN_LEN and word.isalpha():
        doubled = collapse_double(word, dictionary, english)
        if doubled:
            return doubled, "closest, 1 edit, doubled letter"

    allowed = max_edits(word)
    if allowed == 0:
        return no_match(word, count, None)

    candidates = process.extract(word, choices, scorer=Levenshtein.distance,
                                 score_cutoff=allowed, limit=100)
    if not candidates:
        return no_match(word, count, None)

    # fewest edits, then medical words, then most common, then most similar
    best = min(candidates, key=lambda c: (
        c[1], not medical_like(c[0], dictionary), -english.get(c[0], 0),
        -JaroWinkler.similarity(word, c[0])))

    # a frequent word is unlikely to be a typo, so only mention the nearest word
    if count > FUZZY_MAX_COUNT:
        return no_match(word, count, best[0])

    return best[0], "closest, %d edit%s" % (best[1], "" if best[1] == 1 else "s")


def column_cells(ws, letter):
    """yield (cell, text) for the text cells of one column"""
    col = column_index_from_string(letter)
    for row in ws.iter_rows(min_row=FIRST_ROW, min_col=col, max_col=col):
        cell = row[0]
        value = cell.value

        # skip empty cells, numbers and formulas
        if not isinstance(value, str) or not value.strip() or value.startswith("="):
            continue
        yield cell, value


def count_column(ws, letter):
    """count the words (and capitalised words) of one column"""
    word_freq = Counter()
    caps_freq = Counter()
    for _, value in column_cells(ws, letter):
        for term in TERM_SPLIT_RE.split(value)[0::2]:
            for token in WORD_RE.findall(term):
                if token.isdigit():
                    continue
                word_freq[token.lower()] += 1
                if token.isalpha() and token.isupper() and 2 <= len(token) <= MAX_ACRONYM_LEN:
                    caps_freq[token.lower()] += 1
    return word_freq, caps_freq


def match_case(original, new):
    """give the corrected word the same capitalisation as the original"""
    if len(original) > 1 and original.isupper():
        return new.upper()
    if original[:1].isupper():
        return new[:1].upper() + new[1:]
    return new


def apply_corrections(ws, letter, fixes, changes):
    """replace the typo words in the cells of one column, keep everything else"""

    # replace one matched word, but only if it is in the fix table
    def replace(m):
        token = m.group(0)
        new = fixes.get(token.lower())
        return new if new else token

    for cell, value in column_cells(ws, letter):

        # sub only touches words, so delimiters and spacing stay as they were,
        # then everything in the cell is lowercased for the final file
        new_value = WORD_RE.sub(replace, value).lower()
        if new_value != value:
            changes.append("%s: %s -> %s" % (cell.coordinate, value, new_value))
            cell.value = new_value


def main():
    ensure_dictionary(DICT_PATH, DICT_URL)
    if not os.path.exists(DICT_PATH):
        sys.exit("error: no dictionary, put one word or term per line in " + DICT_PATH)

    dictionary = load_dictionary_words(DICT_PATH)
    english = load_english_words()
    print("dictionary words loaded: %d" % len(dictionary))

    if os.path.exists(CUSTOM_PATH):
        dictionary |= load_dictionary_words(CUSTOM_PATH)
        print("custom terms loaded from %s" % CUSTOM_PATH)

    choices = sorted(dictionary | set(english))

    # open the workbook for editing. keep_vba keeps the macros of an .xlsm file,
    # and data_only is False so formulas in other columns stay formulas
    try:
        wb = load_workbook(EXCEL_PATH, keep_vba=EXCEL_PATH.lower().endswith(".xlsm"))
    except FileNotFoundError as err:
        sys.exit("error: " + str(err))

    ws = wb.active
    cache = {}
    changes = []
    word_log = []

    with open(OUTPUT_PATH, "w", encoding="utf-8") as fp:
        for letter in COLUMN_LETTERS:
            word_freq, caps_freq = count_column(ws, letter)
            tally = Counter()

            # table of word -> corrected word, filled with the typos only
            fixes = {}

            for word, count in sorted(word_freq.items(), key=lambda kv: (-kv[1], kv[0])):
                key = (word, count > FUZZY_MAX_COUNT, caps_freq.get(word, 0) >= UPPER_MIN_COUNT)
                if key not in cache:
                    cache[key] = find_match(word, count, key[2], dictionary, english, choices)
                matched, label = cache[key]
                tally[label.split(",")[0].split(" (")[0]] += 1

                if matched is None:
                    fp.write("%s: %s (%d) -> %s\n" % (letter, word, count, label))

                    # a frequent word with a nearest-word note is replaced too
                    if APPLY_NEAREST and "nearest word: " in label:
                        nearest = label.split("nearest word: ")[1].rstrip(")")
                        is_short = word.isalpha() and len(word) <= SHORT_LEN
                        if not (SKIP_SHORT_NEAREST and is_short):
                            fixes[word] = nearest
                            word_log.append("%s: %s (%d) -> %s [nearest word, frequent]"
                                            % (letter, word, count, nearest))
                else:
                    fp.write("%s: %s (%d) -> %s [%s]\n" % (letter, word, count, matched, label))

                    # a closest match is a typo that gets replaced
                    if label.startswith("closest") and matched != word:
                        fixes[word] = matched
                        word_log.append("%s: %s (%d) -> %s [%s]"
                                        % (letter, word, count, matched, label))

            print("column %s: %d distinct words, %d exact, %d english, %d derived, "
                  "%d acronym, %d closest, %d no match" % (
                      letter, len(word_freq), tally["exact"], tally["english"],
                      tally["derived"], tally["acronym"], tally["closest"],
                      tally["NO MATCH"]))

            # edit this column in the workbook
            apply_corrections(ws, letter, fixes, changes)

    # save to a new file, the original is not touched
    wb.save(CORRECTED_PATH)
    wb.close()

    # log every edited cell so the changes can be reviewed
    with open(CHANGES_PATH, "w", encoding="utf-8") as fp:
        fp.write("\n".join(changes) + ("\n" if changes else ""))

    # log every word that was replaced, with how often it occurred
    with open(WORD_CHANGES_PATH, "w", encoding="utf-8") as fp:
        fp.write("\n".join(word_log) + ("\n" if word_log else ""))

    print("words replaced: %d" % len(word_log))
    print("cells changed: %d" % len(changes))
    print("corrected workbook: %s" % CORRECTED_PATH)
    print("word report: %s, word changes: %s, cell changes: %s" % (OUTPUT_PATH, WORD_CHANGES_PATH, CHANGES_PATH))


if __name__ == "__main__":
    main()

#
# end of file
