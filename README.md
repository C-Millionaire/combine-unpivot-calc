# Combine & Unpivot for Calc

A free LibreOffice Calc extension (Tools > Add-Ons > Combine & Unpivot):

- **Combine sheets** or **combine files** (.ods, .xlsx, .xls, .csv) into one new sheet, with columns matched by heading
- **Unpivot table**: turn a wide table into a long one

Results always go to a new sheet. Existing sheets and files are not changed.

![Combined result](listing/1-combined-result.png)

**Install:** get it from the [LibreOffice extension gallery](https://extensions.libreoffice.org/en/extensions/show/99925) or download the `.oxt` from the [releases](https://github.com/C-Millionaire/combine-unpivot-calc/releases), then Tools > Extensions > Add. Needs LibreOffice 24.8 or newer. Tested on Linux with 24.8, 25.2, 25.8 and 26.8.

**Build:** `./build.sh`. **Test:** `python3 test/test_core.py`, then `GUI=1 test/run_lo.sh` (or `test/all.sh` to include versions unpacked in `~/opt/lo-old`) (needs Xvfb, xdotool, xfwm4, ImageMagick, openpyxl and LibreOffice with a GTK backend; uses a throwaway profile).

Made with AI assistance (Claude). MIT licence, see `ext/LICENSE`.
