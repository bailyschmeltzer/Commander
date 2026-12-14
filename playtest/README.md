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
- Reads browser deck records from the existing local deck and legacy state keys.
- Includes isolated debug panel, action log, smoke checklist, and session import/export.
- If browser storage is blocked or full, a persistent warning explains that
  changes may be in memory only. Export the session before leaving; the browser
  also warns before navigation. If an existing session cannot be read, it is not
  overwritten. Restore storage access and reload to recover it, exporting any
  current work first.

## Discover and Cascade
- In Deck, enter the Discover number or the mana value of the spell with Cascade,
  then choose Discover or Cascade. Card lookup requires login and a connection.
- Review the revealed cards and choose the result. Play puts the chosen card on
  the battlefield, including instants and sorceries; resolve their effects and
  move them as needed. Check that the spell or face meets the ability's mana-value
  restriction. Discover can instead put the card into hand; Cascade can be
  declined, putting the card on the bottom. Other revealed cards return to the
  bottom in random order.
- The lab does not model the stack, casting restrictions, triggers, or spell
  effects. Cancel leaves the library unchanged; Undo reverses a completed action.

## Opening-hand odds
- Select a saved deck and enter a card name or type, plus the minimum number of
  matching cards. The result is the exact chance in a fresh seven-card hand,
  without replacement, excluding commanders and without modeling mulligans.
- Type matching uses the front face. Cards without a type line may make type
  matches incomplete; the calculator warns when this information is missing.
- Changing the deck or search criteria clears the result and cancels any older
  calculation response.

## Safe Removal
1. Delete `playtest.html`.
2. Delete the `playtest/` folder.
3. Remove the optional link added in `decklists.html`.
