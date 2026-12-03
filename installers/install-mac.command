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

# optional: install fonts placed in the 'font' folder
if ls font/*.[tToO][tTtT][fF] >/dev/null 2>&1; then
  mkdir -p "$HOME/Library/Fonts"
  cp font/*.[tToO][tTtT][fF] "$HOME/Library/Fonts/" && echo "  ✓ Font installed."
fi

echo ""
echo "  Quit Word completely (Cmd+Q), open it again,"
echo "  then click  مصحف ورش  on the Home tab."
echo ""
read -n 1 -s -r -p "  Press any key to close..."
echo ""
