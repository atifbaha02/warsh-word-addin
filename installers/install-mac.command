#!/bin/bash
# Warsh Word Add-in – installer for Word on Mac (double-click to run)
cd "$(dirname "$0")" || exit 1
ADDIN_ID="68ce61cb-1f80-482f-ad69-a47acba6baa4"
WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"

echo ""
echo "  مصحف ورش – Warsh Word Add-in"
echo "  ------------------------------"

if [ ! -f "manifest.xml" ]; then
  echo "  [!] manifest.xml was not found next to this installer."
  echo "      Keep install-mac.command and manifest.xml in the same folder."
  read -n 1 -s -r -p "  Press any key to close..."; exit 1
fi
if grep -q "YOUR-USERNAME" manifest.xml; then
  echo "  [!] manifest.xml still contains YOUR-USERNAME."
  echo "      Replace it with the GitHub username first."
  read -n 1 -s -r -p "  Press any key to close..."; exit 1
fi

mkdir -p "$WEF"
# remove any older copy of this add-in (whatever its file name)
for f in "$WEF"/*.xml; do
  [ -f "$f" ] && grep -q "$ADDIN_ID" "$f" && rm -f "$f"
done
cp "manifest.xml" "$WEF/warsh-word-addin.xml"
echo "  ✓ Add-in installed."

# font: install AALMAGHRIBI only if it is not already on this Mac
FONT_OK=0
for d in "$HOME/Library/Fonts" "/Library/Fonts" "/System/Library/Fonts"; do
  ls "$d" 2>/dev/null | grep -qi "aalmaghribi" && FONT_OK=1
done
if [ "$FONT_OK" = 0 ] && command -v mdfind >/dev/null 2>&1; then
  mdfind "kMDItemFonts == 'AALMAGHRIBI'" 2>/dev/null | grep -q . && FONT_OK=1
fi
if [ "$FONT_OK" = 1 ]; then
  echo "  ✓ Font AALMAGHRIBI is already installed (skipped)."
elif ls font/*.[tToO][tTtT][fF] >/dev/null 2>&1; then
  mkdir -p "$HOME/Library/Fonts"
  for f in font/*.[tToO][tTtT][fF]; do
    cp "$f" "$HOME/Library/Fonts/" && chmod 644 "$HOME/Library/Fonts/$(basename "$f")"
  done
  echo "  ✓ Font AALMAGHRIBI installed."
else
  echo "  [!] Font AALMAGHRIBI not found in the 'font' folder. Please install it manually."
fi

echo ""
echo "  Quit Word completely (Cmd+Q), open it again,"
echo "  then click  مصحف ورش  on the Home tab."
echo ""
read -n 1 -s -r -p "  Press any key to close..."
echo ""
