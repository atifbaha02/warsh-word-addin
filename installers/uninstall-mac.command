#!/bin/bash
# Warsh Word Add-in – uninstaller for Word on Mac
ADDIN_ID="68ce61cb-1f80-482f-ad69-a47acba6baa4"
WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
for f in "$WEF"/*.xml; do
  [ -f "$f" ] && grep -q "$ADDIN_ID" "$f" && rm -f "$f"
done
echo ""
echo "  Removed. Quit Word (Cmd+Q) and open it again."
echo "  (The AALMAGHRIBI fonts were left installed.)"
echo ""
read -n 1 -s -r -p "  Press any key to close..."
echo ""
