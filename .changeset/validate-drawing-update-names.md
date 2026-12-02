---
"excelmcp": patch
---

Drawing commands reject names already used by another drawing on the worksheet before adding or renaming an object. Selecting a drawing by name reports a conflict if existing drawings already share that name. `drawing.update-object` also rejects blank names and names longer than 254 characters before changing the drawing.
