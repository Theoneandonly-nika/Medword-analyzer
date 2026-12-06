#!/usr/bin/env python3
#
# file: extract_words.py
#
# revision history:
#
# 20261017 (NE): initial version
# 20261017 (NE): handle several columns (Q diagnosis, R medications), one
#                pair of csv files per column
# 20261017 (NE): write a single file with one line per word showing the
#                dictionary word it matched
# 20261017 (NE): trust common english words, and only look for a closest
#                match for rare words, to avoid wrong suggestions
# 20261017 (NE): for frequent words, show the nearest medical word as a note
#                instead of treating it as a match
# 20261017 (NE): also search common english words for the closest match, rank
#                ties by word frequency, and allow 3 edits for long words
# 20261017 (NE): among equally close words, prefer medical words and their
#                plurals over ordinary english words
# 20261017 (NE): accept words built from a known word plus a common prefix or
#                suffix, and read an optional custom_terms.txt of accepted words
# 20261017 (NE): flag frequent short words as possible acronyms, and accept
#                words that are written in capitals somewhere in the column
#
# This script reads columns of an Excel (.xlsm) file, splits every cell into
# words, lowercases them, and looks each distinct word up in a medical
# dictionary and in a list of common english words. It writes one text file
# with one line per word, saying which dictionary word it matched (exactly,
# as common english, or the closest word within a few edits for rare words)
# or that nothing matched. The Excel file is only read, never changed.
#------------------------------------------------------------------------------

# import importlib.resources to find the english word list shipped with symspellpy
import importlib.resources

# import os for checking whether the dictionary file exists
import os

# import re for finding words and splitting cells into terms
import re

# import sys so we can exit with a message on bad input
import sys

# import urllib.request for downloading the medical word list
import urllib.request

# import Counter for counting how often words occur
from collections import Counter

# import openpyxl to read the excel file
from openpyxl import load_workbook

# import the helper that converts a column letter (e.g., "B") to an index
from openpyxl.utils import column_index_from_string

# import rapidfuzz for finding the closest dictionary word
from rapidfuzz import process

# import the Jaro-Winkler scorer, used to break ties between equally close words
from rapidfuzz.distance import JaroWinkler

# import the Levenshtein distance (number of edits between two words)
from rapidfuzz.distance import Levenshtein

# set the path of the input excel file (change this to your file)
EXCEL_PATH = "data.xlsm"

# set the letters of the columns to read (Q is diagnosis, R is medications)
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

# set the path of the output file (one line per word)
OUTPUT_PATH = "matches.txt"

# compile the pattern that finds words (letters, digits, hyphens, apostrophes)
WORD_RE = re.compile(r"[\w'-]+")

# compile the pattern that separates terms in a cell (kept by the capture group)
TERM_SPLIT_RE = re.compile(r"([,;|\n]+)")

# define a function that downloads the medical word list if it is missing
def ensure_dictionary(path, url):

    # nothing to do if the dictionary already exists
    if os.path.exists(path):

        # report success
        return True

    # try to download the word list
    try:

        # tell the user what is happening
        print("downloading medical word list to %s ..." % path)

        # download the file
        urllib.request.urlretrieve(url, path)

        # report success
        return True

    # catch network and file errors
    except OSError as err:

        # warn the user
        print("warning: could not download the word list: %s" % err)

        # remove a partly downloaded file so it is not mistaken for a real one
        if os.path.exists(path):

            # delete the partial file
            os.remove(path)

        # report failure
        return False

# define a function that loads the words of the dictionary into a set
def load_dictionary_words(path):

    # open the dictionary file for reading
    with open(path, "r", encoding="utf-8") as fp:

        # collect every lowercase word of every line into a set
        return {w for line in fp for w in WORD_RE.findall(line.lower())}

# define a function that loads the common english words and their counts
def load_english_words():

    # find the english frequency file that ships with symspellpy
    path = str(importlib.resources.files("symspellpy").joinpath(
        "frequency_dictionary_en_82_765.txt"))

    # create the dictionary of common english words and their counts
    words = {}

    # open the frequency file for reading
    with open(path, "r", encoding="utf-8") as fp:

        # loop over the lines (a word and its count)
        for line in fp:

            # split the line into the word and the count
            parts = line.split()

            # keep the word only if it is common enough
            if len(parts) == 2 and int(parts[1]) >= ENGLISH_MIN_COUNT:

                # store the word with its count
                words[parts[0]] = int(parts[1])

    # return the dictionary
    return words

# define a function that gives the number of edits allowed for a word
def max_edits(word):

    # very short words are never matched loosely
    if len(word) < 4:

        # no edits allowed
        return 0

    # short words may differ by one edit
    if len(word) < 6:

        # one edit allowed
        return 1

    # medium words may differ by two edits
    if len(word) < 10:

        # two edits allowed
        return 2

    # long words may differ by three edits
    return 3

# define a function that tells whether a word is a medical word or its plural
def medical_like(word, dictionary):

    # a word in the medical dictionary is medical
    if word in dictionary:

        # it is medical
        return True

    # a plural ending in ies counts if the singular ending in y is medical
    if word.endswith("ies") and word[:-3] + "y" in dictionary:

        # it is a medical plural
        return True

    # a plural ending in es counts if the singular is medical
    if word.endswith("es") and word[:-2] in dictionary:

        # it is a medical plural
        return True

    # a plural ending in s counts if the singular is medical
    if word.endswith("s") and word[:-1] in dictionary:

        # it is a medical plural
        return True

    # otherwise it is not medical
    return False

# define a function that finds a known word that a word is built from
def derived_stem(word, dictionary, english):

    # try no prefix and every prefix
    for pre in ("",) + PREFIXES:

        # skip prefixes the word does not start with
        if not word.startswith(pre):

            # try the next prefix
            continue

        # remove the prefix
        rest = word[len(pre):]

        # try no suffix and every suffix
        for suf in ("",) + SUFFIXES:

            # skip suffixes the word does not end with
            if not rest.endswith(suf):

                # try the next suffix
                continue

            # skip the case of no prefix and no suffix
            if not pre and not suf:

                # try the next suffix
                continue

            # remove the suffix to get the stem
            stem = rest[:len(rest) - len(suf)]

            # skip y + ness, ly or ful, because that is a common misspelling (dizzyness)
            if stem.endswith("y") and suf in ("ness", "ly", "ful"):

                # try the next suffix
                continue

            # accept the word if the stem is long enough and known
            if len(stem) >= MIN_STEM and (stem in dictionary or stem in english):

                # return the stem
                return stem

    # nothing was found
    return None

# define a function that builds the result for a word with no match
def no_match(word, count, nearest):

    # rare words just get a plain label
    if count <= FUZZY_MAX_COUNT:

        # nothing matched
        return None, "NO MATCH"

    # a frequent short word may be an acronym or abbreviation
    kind = "short word, possibly an acronym" if word.isalpha() and len(word) <= SHORT_LEN else "word"

    # mention the nearest word if there is one
    if nearest:

        # report no match, with the nearest word as a note
        return None, "NO MATCH (frequent %s, nearest word: %s)" % (kind, nearest)

    # report no match with only the kind of word
    return None, "NO MATCH (frequent %s)" % kind

# define a function that finds the dictionary word a word matches
def find_match(word, count, is_acronym, dictionary, english, choices):

    # an exact match is the best case
    if word in dictionary:

        # report the word itself
        return word, "exact"

    # a common english word needs no medical match
    if word in english:

        # report the word itself
        return word, "english"

    # a hyphenated word matches if every part is a known word
    if "-" in word and all(p in dictionary or p in english
                           for p in word.split("-") if p):

        # report the word itself
        return word, "exact, all parts"

    # a word built from a known word and a common prefix or suffix is accepted
    stem = derived_stem(word, dictionary, english)

    # report it if there is a stem
    if stem:

        # report the word itself and the word it is built from
        return word, "derived, stem: %s" % stem

    # a word that is written in capitals elsewhere in the column is an acronym
    if is_acronym:

        # report the word itself
        return word, "acronym, seen in capitals"

    # find how many edits are allowed for this word
    allowed = max_edits(word)

    # give up if no loose matching is allowed
    if allowed == 0:

        # nothing matched
        return no_match(word, count, None)

    # collect the dictionary words within the allowed number of edits
    candidates = process.extract(word, choices, scorer=Levenshtein.distance,
                                 score_cutoff=allowed, limit=100)

    # give up if there are none
    if not candidates:

        # nothing matched
        return no_match(word, count, None)

    # pick the fewest edits first, then medical words, then the most common word,
    # then the most similar spelling
    best = min(candidates, key=lambda c: (
        c[1], not medical_like(c[0], dictionary), -english.get(c[0], 0),
        -JaroWinkler.similarity(word, c[0])))

    # a frequent word is unlikely to be a typo, so only mention the nearest word
    if count > FUZZY_MAX_COUNT:

        # report no match, with the nearest word as a note
        return no_match(word, count, best[0])

    # report the closest word and the number of edits
    return best[0], "closest, %d edit%s" % (best[1], "" if best[1] == 1 else "s")

# define a function that counts the words (and capitalised words) of one column
def extract_column(ws, letter):

    # convert the column letter to a numeric index
    col = column_index_from_string(letter)

    # create the counter for single words
    word_freq = Counter()

    # create the counter for words written in capitals
    caps_freq = Counter()

    # loop over the cells of the chosen column only
    for (value,) in ws.iter_rows(min_row=FIRST_ROW, min_col=col, max_col=col,
                                 values_only=True):

        # skip empty cells and numbers
        if not isinstance(value, str) or not value.strip():

            # move on to the next row
            continue

        # loop over the terms in the cell (even entries are terms, odd are delimiters)
        for term in TERM_SPLIT_RE.split(value)[0::2]:

            # loop over the words of the term in their original case
            for token in WORD_RE.findall(term):

                # skip pure numbers
                if token.isdigit():

                    # move on to the next word
                    continue

                # count the word in lowercase
                word_freq[token.lower()] += 1

                # also count it if it is written in capitals and acronym-sized
                if token.isalpha() and token.isupper() and 2 <= len(token) <= MAX_ACRONYM_LEN:

                    # count the capitals
                    caps_freq[token.lower()] += 1

    # return both counters
    return word_freq, caps_freq

# define the main function
def main():

    # download the medical word list if it is missing
    ensure_dictionary(DICT_PATH, DICT_URL)

    # quit if there is still no dictionary
    if not os.path.exists(DICT_PATH):

        # explain what to do
        sys.exit("error: no dictionary, put one word or term per line in " + DICT_PATH)

    # load the dictionary words
    dictionary = load_dictionary_words(DICT_PATH)

    # load the common english words
    english = load_english_words()

    # tell the user how many dictionary words were loaded
    print("dictionary words loaded: %d" % len(dictionary))

    # add the accepted words from the custom file if there is one
    if os.path.exists(CUSTOM_PATH):

        # add them to the dictionary
        dictionary |= load_dictionary_words(CUSTOM_PATH)

        # tell the user the custom file was used
        print("custom terms loaded from %s" % CUSTOM_PATH)

    # keep a sorted list of medical and common english words for rapidfuzz
    choices = sorted(dictionary | set(english))

    # try to open the workbook
    try:

        # open read-only and use stored values, so nothing is modified
        wb = load_workbook(EXCEL_PATH, read_only=True, data_only=True)

    # exit with a readable message if the file is missing
    except FileNotFoundError as err:

        # print the error and quit
        sys.exit("error: " + str(err))

    # select the active (first) sheet
    ws = wb.active

    # create a cache so a word is only looked up once
    cache = {}

    # open the output file for writing
    with open(OUTPUT_PATH, "w", encoding="utf-8") as fp:

        # loop over the columns to read
        for letter in COLUMN_LETTERS:

            # count the words of this column
            word_freq, caps_freq = extract_column(ws, letter)

            # start the tallies for this column
            tally = Counter()

            # loop over the words, most common first and then alphabetical
            for word, count in sorted(word_freq.items(), key=lambda kv: (-kv[1], kv[0])):

                # build the cache key (frequent words and acronyms are treated differently)
                key = (word, count > FUZZY_MAX_COUNT, caps_freq.get(word, 0) >= UPPER_MIN_COUNT)

                # look the word up only if it is not in the cache yet
                if key not in cache:

                    # find the dictionary word it matches
                    cache[key] = find_match(word, count, key[2], dictionary, english, choices)

                # get the match and the label from the cache
                matched, label = cache[key]

                # count the kind of match
                tally[label.split(",")[0].split(" (")[0]] += 1

                # write the line, naming the matched word if there is one
                if matched is None:

                    # write a line for a word with no match (the label may carry a note)
                    fp.write("%s: %s (%d) -> %s\n" % (letter, word, count, label))

                # otherwise name the matched word
                else:

                    # write a line for a word with a match
                    fp.write("%s: %s (%d) -> %s [%s]\n" % (letter, word, count, matched, label))

            # print the tallies of this column
            print("column %s: %d distinct words, %d exact, %d english, %d derived, "
                  "%d acronym, %d closest, %d no match" % (
                      letter, len(word_freq), tally["exact"], tally["english"],
                      tally["derived"], tally["acronym"], tally["closest"],
                      tally["NO MATCH"]))

    # close the workbook
    wb.close()

    # tell the user where the output is
    print("written to %s" % OUTPUT_PATH)

# run main only when the script is executed directly
if __name__ == "__main__":

    # call the main function
    main()

#
# end of file
