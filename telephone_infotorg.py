"""
telephone_infotorg.py - phone number lookup via Infotorg Nummeropplysning
(nummeropplysning.infotorg.no). Drop-in replacement for telephone.py: it is
started by app5.py in exactly the same way:

    python telephone_infotorg.py <path-to-excel-file>

What it does
------------
* Reads the sheet(s) named "Private" / "Private 2024" ... (private persons only;
  companies are never looked up).
* For every person it searches "NAME POSTALCODE" and accepts a result card
  only if BOTH the name and the postal code match.
* If the card has several numbers, only a MOBILE number is used (starts with 4 or 9).
* If several different persons match (same name + postal code, different
  address), the result is "-" (a wrong number is worse than none).
* No second search without the postal code.
* Found mobile numbers are cached for 90 days (phone_cache.sqlite3, shared with the
  old script), so repeated people cost no request. PHONE_CACHE=0 switches it off.
* Polite pace: one request every ~6-8 s across ALL running copies (shared
  lock file), and it stops by itself if the site shows a block / captcha, or
  does not answer 3 times in a row. Rows not processed then get
  "BLOCKED - retry later".
* Everything printed is also appended to telephone_live.log next to this script
  (watch it with: tail -f telephone_live.log).
* The finished file is saved as "<name> (T).xlsx", like the old script.
"""
# ============================================================
# FORCE UTF-8 OUTPUT (the script is started via subprocess by app5.py)
# ============================================================
import sys
import io

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
else:
