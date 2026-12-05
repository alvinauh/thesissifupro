import re

# Malaysian naming: Malay names (and Indian/Sarawak names with a/l, a/p, anak) have no surname, so they
# are cited by the given name ("Shazalinda, 2025") and listed uninverted in the reference list.
# Names without a marker (bin/binti, a patronym like Mohd/Abdul, or a Malay given-name prefix) cannot be
# told apart from other names and keep the surname rule.
_MALAY_LINKS = {"bin", "binti", "bte", "bt", "bt.", "b.", "a/l", "a/p", "anak", "s/o", "d/o"}
_MALAY_PATRONYM = {"mohd", "mohamad", "mohammad", "muhammad", "muhamad", "mohamed", "mohammed",
                   "ahmad", "abdul", "abd", "md", "haji", "hj", "hjh"}
_MALAY_GIVEN_START = {"mohd", "muhammad", "muhamad", "mohamad", "mohammad", "nur", "nurul", "siti",
                      "noor", "nik", "wan", "abdul", "abd"}


def _tokens(name: str) -> list[str]:
    return name.replace(",", " ").split()


def is_malay_name(name: str) -> bool:
    low = [t.lower() for t in _tokens(name)]
    if len(low) < 2:
        return False
    return (any(t in _MALAY_LINKS for t in low)
            or any(t in _MALAY_PATRONYM for t in low[1:])
            or low[0] in _MALAY_GIVEN_START)


def malay_given_name(name: str) -> str:
    """'Shazalinda Mohammad Zaki' -> 'Shazalinda'; 'Nur Aisyah binti Kamaruddin' -> 'Nur Aisyah'."""
    toks = _tokens(name)
    low = [t.lower() for t in toks]
    for i, t in enumerate(low):
        if t in _MALAY_LINKS:
            return " ".join(toks[:i]) or toks[0]
    for i, t in enumerate(low[1:], start=1):
        if t in _MALAY_PATRONYM:
            return " ".join(toks[:i]) if i > 1 or low[0] not in _MALAY_GIVEN_START else " ".join(toks[:2])
    # Leading prefix ("Mohd Yusri Ibrahim"): the given name is the prefix plus the next word.
    return " ".join(toks[:2]) if low[0] in _MALAY_GIVEN_START else toks[0]
