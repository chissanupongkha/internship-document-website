# -*- coding: utf-8 -*-
"""Helpers for personal names: first name, optional middle name, last name."""
import re

_SPACES = re.compile(r'\s+')
_PREFIX_RE = re.compile(r'^(นางสาว|นาง|นาย|น\.ส\.?|mrs\.?|mr\.?|ms\.?|miss)\s*', re.I)


def clean(value):
    """Trim and collapse repeated spaces; None becomes ''."""
    return _SPACES.sub(' ', str(value or '')).strip()


def strip_prefix(value):
    return _PREFIX_RE.sub('', clean(value), count=1).strip()


def join_name(*parts):
    """Join the parts that are not empty, so a missing middle name leaves no gap."""
    return ' '.join(p for p in (clean(x) for x in parts) if p)


def split_full_name(full):
    """
    Split one full-name string into (first, middle, last, needs_check).

    2 words -> first, last.  3 or more -> first, the words in between are the
    middle name, last word is the last name; needs_check is True because a
    long name could also be a surname made of two words.  1 word -> first only.
    """
    words = strip_prefix(full).split(' ') if strip_prefix(full) else []
    if not words:
        return '', '', '', False
    if len(words) == 1:
        return words[0], '', '', True
    if len(words) == 2:
        return words[0], '', words[1], False
    return words[0], ' '.join(words[1:-1]), words[-1], True
