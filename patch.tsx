import { useState } from "react";
// testing component logic
const [visibleLines, setVisibleLines] = useState<Record<string, boolean>>({
  "Maximum": true,
  "Average": true,
  "Minimum": true,
  "Max-Min": true,
  "STDEV": true,
  "CPK": true,
  "Upper Limit": true,
  "Lower Limit": true
});
