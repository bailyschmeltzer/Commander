# Playtest Lab Isolation Notes

This feature is intentionally isolated from the main app runtime.

## Files
- playtest.html
- playtest/playtest.css
- playtest/playtest.js

## Separation Rules
- Does not load `app.js`.
- Does not depend on shared page scripts.
- Uses its own local storage key: `commanderPlaytestSessionV2`.
- Only reads saved deck data from `commanderDeckRecords`.
- Includes isolated debug panel, action log, smoke checklist, and session import/export.

## Discover and Cascade
- In Deck, enter the Discover number or the mana value of the spell with Cascade,
  then choose Discover or Cascade. Card lookup requires login and a connection.
- Review the revealed cards and choose the result. A card chosen for casting stays
  in exile; move it manually and check that the spell or face meets the ability's
  mana-value restriction. Discover can instead put it into hand. The other
  revealed cards return to the bottom in random order.
- The lab does not model the stack, casting restrictions, triggers, or spell
  effects. Cancel leaves the library unchanged; Undo reverses a completed action.

## Safe Removal
1. Delete `playtest.html`.
2. Delete the `playtest/` folder.
3. Remove the optional link added in `decklists.html`.
