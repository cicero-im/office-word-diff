<!-- 72f4027a-bd2d-4efb-b7a8-a278c97359d8 9d9c5f4d-87c0-48de-9e66-9cddc676aada -->
# Refactor Text Synchronization Engine - Strategy Pattern

## Overview

Eliminate logic duplication between `word-adapter.js` and `replay-word-adapter.js` by moving all search strategy logic to `anchor-finder.js`. Adapters become "dumb wrappers" implementing a unified interface. Implement Hybrid relative-offset strategy to fix whitespace handling (Test Run 18) and add fail-safe logic to prevent ghost text corruption.

## Architecture Clarification

### Role Separation (Prevent "God Object" Anti-Pattern)

**diff-orchestrator.js (Strategic/Planning Layer):**

- Decides **what** needs to happen (e.g., "Change 'cat' to 'dog'")
- Deals in abstract tokens and operations
- Generates spans with `origText`, `newText`, `beforeContext`, `afterContext`
- Does NOT know about Word Ranges, coordinates, or document structure

**anchor-finder.js (Tactical/Locating Layer):**

- Decides **where** it happens physically in the document
- Deals with Ranges, coordinates, whitespace, hidden characters
- Takes spans from orchestrator and finds physical locations
- Returns `{targetRange, insertLocation, strategy}` for adapter to execute
- Does NOT call Word API directly - uses adapter interface

**Adapters (Execution Layer - "Dumb Wrappers"):**

- Execute the "where" instructions from anchor-finder
- Provide unified interface for Word API operations
- Handle async/sync complexity internally

## Phase 1: Refactor anchor-finder.js (The "Brain")

### 1.1 Extract Strategy Functions from word-adapter.js

Move the following private methods from `word-adapter.js` to `anchor-finder.js` as pure strategy functions:

- `_searchByPrimaryAnchor` → `strategyPrimaryAnchor(adapter, selectionRange, span, context)`
- `_searchByContextCombination` → `strategyContextCombination(adapter, selectionRange, span, context)`
- `_searchByNormalizedSpacing` → `strategyNormalizedSpacing(adapter, selectionRange, span, context)`
- `_searchByOrigTextOnly` → `strategyOrigTextOnly(adapter, selectionRange, span, context)`
- `_searchByFuzzyScan` → `strategyFuzzyScan(adapter, selectionRange, span, context)`
- `_searchByInsertionPoints` → `strategyInsertionPoints(adapter, selectionRange, span, context)` (enhanced with Hybrid logic)

**Key Changes:**

- All strategies accept `adapter` as first parameter (for API calls)
- Strategies use `adapter.search()`, `adapter.expandTo()`, `adapter.getRangeLocation()` instead of direct Word API calls
- Return format: `{ targetRange: Range, insertLocation: 'End'|'Start'|'Replace', strategy: string }` or `null`

### 1.2 Implement Hybrid Relative-Offset Strategy (Enhance InsertionPoints)

Enhance `strategyInsertionPoints` with Hybrid logic to fix Test Run 18:

**Algorithm:**

1. Search for `beforeContext` using `adapter.search(selectionRange, beforeContext, {ignoreSpace: true})`
2. Search for `afterContext` using `adapter.search(selectionRange, afterContext, {ignoreSpace: true})`
3. If both found:

   - Get gap range: `gapRange = adapter.getRangeBetween(rangeA, rangeB)` (uses `expandTo()`)
   - Get gap text: `gapText = gapRange.getText()` (requires `load()` + `sync()` for Word)
   - Check if gap is ignorable: `/[\\s\\n\\r\\u00A0.,;:!?\\-()\\[\\]{}'"]*/.test(gapText)`
   - If ignorable, return `{ targetRange: rangeA, insertLocation: 'End', strategy: 'HybridRelative' }`

4. Fallback to existing InsertionPoints logic if Hybrid fails

**Critical:** Use `adapter.getRangeLocation(rangeA, 'End')` to create zero-width cursor, NOT `moveStart()`/`moveEnd()`.

### 1.3 Implement Fail-Safe Logic

Add fail-safe check in `strategyPrimaryAnchor` and `strategyOrigTextOnly`:

**After finding candidate range:**

1. Load range text: `candidateRange.load('text')` + `await context.sync()`
2. Compare lengths: `similarity = candidateRange.text.length / span.origText.trim().length`
3. If `similarity < 0.9` and expansion fails, return `null` (prevent partial match corruption)

### 1.4 Refactor findAnchorRange Function

Update `findAnchorRange(selectionRange, span, adapter, context)` to:

- Call strategy functions in order
- Return standardized format: `{ targetRange, insertLocation, strategy }` or `null`
- Remove all direct Word API calls (delegate to adapter)

## Phase 2: Refactor word-adapter.js (Live Adapter - "Dumb Wrapper")

### 2.1 Remove All Strategy Methods

Delete:

- `_searchByPrimaryAnchor`
- `_searchByContextCombination`
- `_searchByNormalizedSpacing`
- `_searchByOrigTextOnly`
- `_searchByFuzzyScan`
- `_searchByInsertionPoints`
- `_findAnchorInContext`
- `_searchWithFallback`
- `_truncateAnchor`
- `_buildAnchor`

### 2.2 Implement Unified Interface Methods

Add these public methods (delegate to Word API):

```javascript
// Search within range
async search(range, query, options = {}) {
  // Wraps range.search(query, {matchCase, matchWholeWord, ignorePunct, ignoreSpace})
  // Returns array of Range objects
}

// Expand range to cover another range
expandTo(rangeStart, rangeEnd) {
  // Wraps rangeStart.expandTo(rangeEnd)
  // Returns new Range
}

// Get range at specific location (for zero-width cursors)
getRangeLocation(range, locationType) {
  // Wraps range.getRange(Word.RangeLocation[locationType])
  // Returns Range (zero-width if locationType is 'start' or 'end')
}

// Get range between two ranges (for gap analysis)
async getRangeBetween(rangeA, rangeB, context) {
  // Uses rangeA.getRange('End').expandTo(rangeB.getRange('Start'))
  // Returns Range representing gap (does NOT load text - use getText() separately)
}

// CRITICAL: Get text from range (abstracts async/sync complexity)
async getText(range, context) {
  // WordAdapter: Handles range.load('text') and context.sync() internally
  // Returns: Promise<string>
  // This abstraction prevents anchor-finder.js from calling load()/sync() directly
}
```

### 2.3 Simplify applyOperation

Update `applyOperation(selectionRange, op, context)`:

1. Call `findAnchorRange(selectionRange, span, this, context)` from anchor-finder.js
2. If result is `null`, log failure and return `false`
3. Execute operation based on `result.insertLocation`:

   - `'End'`: `result.targetRange.getRange('End').insertText(newText, Word.InsertLocation.after)`
   - `'Start'`: `result.targetRange.getRange('Start').insertText(newText, Word.InsertLocation.before)`
   - `'Replace'`: `result.targetRange.insertText(newText, Word.InsertLocation.replace)`

4. Remove all inline anchor-finding logic

## Phase 3: Refactor replay-word-adapter.js (Simulation Adapter - "Dumb Wrapper")

### 3.1 Remove Duplicated Strategy Logic

Delete:

- `_searchByInsertionPoints` method
- Any inline anchor-finding logic in `applyOperation`

### 3.2 Implement Same Unified Interface

Add same methods as word-adapter.js (using string manipulation):

```javascript
// Search within range (string search)
async search(range, query, options = {}) {
  // String search with ignoreSpace/ignorePunct simulation
  // Returns array of MockRange objects
}

// Expand range (string manipulation)
expandTo(rangeStart, rangeEnd) {
  // Returns new MockRange(start: rangeStart.start, end: rangeEnd.end)
}

// Get range at location (string manipulation)
getRangeLocation(range, locationType) {
  // Returns MockRange:
  // - 'start': (start: range.start, end: range.start) - zero-width
  // - 'end': (start: range.end, end: range.end) - zero-width
  // - 'whole': range (unchanged)
}

// Get range between (string manipulation)
async getRangeBetween(rangeA, rangeB, context) {
  // Returns MockRange(start: rangeA.end, end: rangeB.start)
  // MockRange.getText() returns gap text
}
```

### 3.3 Update MockRange Class

Add `getRange(locationType)` method to MockRange:

- `'Start'`: Return `new MockRange(this.documentRef, this.start, this.start)`
- `'End'`: Return `new MockRange(this.documentRef, this.end, this.end)`
- `'Whole'`: Return `this`

### 3.4 Simplify applyOperation

Match word-adapter.js structure:

1. Call `findAnchorRange(selectionRange, span, this, context)`
2. Execute based on `result.insertLocation`
3. Remove all inline strategy logic

## Phase 4: Helper Functions

### 4.1 Move Helper Functions to anchor-finder.js

Move from word-adapter.js:

- `_truncateAnchor` → `truncateAnchor(anchor, maxLength)`
- `_buildAnchor` → `buildAnchor(span)` (already exists, verify it matches)

### 4.2 Create Adapter Helper

Add `_searchWithFallback(adapter, selectionRange, query, context, options)` to anchor-finder.js:

- Wraps `adapter.search()` with error handling
- Returns first result or `null`

## Verification

### Test Cases to Verify

1. **Test Run 18** (`tests/integration.test-run-18-failures.spec.js`):

   - "REPLACE with empty origText in middle of sentence" should pass
   - Hybrid strategy should find insertion point between "confidential." and "It"

2. **Truncated Anchor** (`tests/integration.truncated-anchor-replace.spec.js`):

   - "Operation with truncated anchor should replace full origText" should pass
   - Fail-safe should prevent partial match corruption

3. **General Tests**:

   - All existing integration tests should continue passing
   - No regression in anchor finding accuracy

## File Changes Summary

### src/lib/anchor-finder.js

- Add all strategy functions (extracted from word-adapter.js)
- Enhance `strategyInsertionPoints` with Hybrid logic
- Add fail-safe checks
- Refactor `findAnchorRange` to use strategy pattern
- Add helper functions (`truncateAnchor`, `searchWithFallback`)

### src/lib/word-adapter.js

- Remove all `_searchBy*` methods (~600 lines)
- Add unified interface methods (`search`, `expandTo`, `getRangeLocation`, `getRangeBetween`)
- Simplify `applyOperation` (~100 lines reduction)

### src/lib/replay-word-adapter.js

- Remove `_searchByInsertionPoints` method
- Add same unified interface methods (string-based implementation)
- Add `getRange()` to MockRange class
- Simplify `applyOperation` to match word-adapter.js structure

## Critical Constraints

1. **NO moveStart/moveEnd**: Use `getRange('End')` for zero-width cursors
2. **Load/Sync Required**: Always `load('text')` + `await context.sync()` before reading range.text
3. **Gap Analysis**: Use `expandTo()` to get range between two ranges, then `getText()`
4. **Unified Interface**: Both adapters must implement identical method signatures
5. **Strategy Return Format**: All strategies return `{targetRange, insertLocation, strategy}` or `null`

### To-dos

- [ ] Extract all strategy methods from word-adapter.js to anchor-finder.js as pure functions
- [ ] Enhance strategyInsertionPoints with Hybrid relative-offset logic (gap analysis)
- [ ] Add fail-safe length check to prevent ghost text corruption (similarity < 0.9)
- [ ] Refactor findAnchorRange to use strategy pattern and return standardized format
- [ ] Implement unified interface methods in word-adapter.js (search, expandTo, getRangeLocation, getRangeBetween)
- [ ] Remove all strategy methods from word-adapter.js and simplify applyOperation
- [ ] Implement same unified interface methods in replay-word-adapter.js (string-based)
- [ ] Add getRange(locationType) method to MockRange class
- [ ] Remove _searchByInsertionPoints and simplify applyOperation in replay-word-adapter.js
- [ ] Run test-run-18 and truncated-anchor-replace tests to verify fixes