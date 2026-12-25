---
"@diceui/pptx-core": patch
---

Two different HSL or scRGB colors on one slide each draw as their own color, where both used to draw as the first one. Short preset color names such as `dkBlue`, `ltGray` and `medBlue` draw as their color instead of black.
