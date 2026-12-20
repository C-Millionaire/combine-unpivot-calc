# Combine & Unpivot for Calc

A free LibreOffice Calc extension (Tools > Add-Ons > Combine & Unpivot):

- **Combine sheets** or **combine files** (.ods, .xlsx, .xls, .csv) into one new sheet, with columns matched by heading
- **Unpivot table**: turn a wide table into a long one

Results always go to a new sheet. Existing sheets and files are not changed.

![Combined result](listing/1-combined-result.png)

**Install:** download the `.oxt` from `dist/`, then Tools > Extensions > Add. Needs LibreOffice 26.8, the only version tested (on Linux).

**Build:** `./build.sh`. **Test:** `python3 test/test_core.py`, then `GUI=1 test/run_lo.sh` (needs Xvfb, xdotool, xfwm4, ImageMagick, openpyxl and LibreOffice with a GTK backend; uses a throwaway profile).

Made with AI assistance (Claude). MIT licence, see `ext/LICENSE`.
