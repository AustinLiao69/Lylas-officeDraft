# Design Guidelines: Flashcard Learning Application

## Design Approach

**Selected Framework**: Design System Approach - Material Design 3
**Rationale**: This is a utility-focused learning tool where clarity, efficiency, and consistent interaction patterns are paramount. Material Design provides excellent patterns for card-based interfaces and state feedback.

**Key Design Principles**:
- **Focus First**: Minimize distractions during study sessions - the card is the hero
- **Clear Hierarchy**: Immediate visual distinction between study mode, import mode, and review mode
- **Tactile Feedback**: Every interaction should feel responsive and satisfying
- **Learning-Optimized**: Typography and spacing optimized for reading comprehension

---

## Core Design Elements

### A. Typography

**Font Family**: 
- Primary: Inter (via Google Fonts CDN) - exceptional readability for both English and Chinese characters
- Monospace: JetBrains Mono - for stats and counters

**Type Scale**:
- Card Front (Question): text-4xl md:text-5xl, font-semibold
- Card Back (Answer): text-3xl md:text-4xl, font-medium  
- Section Headers: text-2xl, font-bold
- Body Text: text-base md:text-lg
- UI Labels: text-sm, font-medium
- Stats/Counters: text-xs uppercase tracking-wide

### B. Layout System

**Spacing Units**: Use Tailwind units of 2, 4, 6, 8, 12, and 16
- Component padding: p-6 to p-8
- Section spacing: space-y-8 to space-y-12
- Card margins: m-4
- Button padding: px-6 py-3

**Grid Structure**:
- Main container: max-w-4xl mx-auto px-4
- Study view: Single centered card (max-w-2xl)
- Stats bar: Full width with inner max-w-4xl
- Import interface: max-w-3xl centered

---

## C. Component Library

### 1. Navigation/Header
- Fixed top bar with app title and session stats
- Elements: Logo/Title (left), Progress Counter (center), Menu Icon (right)
- Stats display: "12/50 cards | 3 marked wrong"
- Height: h-16, subtle bottom border

### 2. Flashcard Component (Primary Focus)

**Card Container**:
- Dimensions: w-full max-w-2xl, aspect ratio 3:2 or min-h-96
- Border radius: rounded-2xl
- Elevation: Deep shadow that changes on flip
- Padding: p-12
- Cursor: cursor-pointer

**Card States**:
- **Front (Question)**: Display word/phrase centered, large typography
- **Back (Answer)**: Display translation/definition centered
- **Flip Animation**: 3D rotate transform on Y-axis (rotateY(180deg)), duration-500
- Add small "Click to flip" hint text at bottom on first card only

**Action Buttons (Below Card)**:
- Layout: Flex row with gap-4, justify-center
- "I Got It Right" button: px-8 py-4, rounded-xl, font-semibold
- "I Got It Wrong" button: px-8 py-4, rounded-xl, font-semibold, distinct visual treatment
- Next Card button: Icon button with arrow, positioned to the right

### 3. Progress Tracking Bar
- Position: Fixed bottom or top of viewport
- Display: Linear progress indicator showing cards completed
- Info: "Card 12 of 50" with visual progress bar
- Dimensions: h-2 progress bar, h-12 total container

### 4. Wrong Answers Review Panel
- Trigger: Button in header "Review Wrong Answers (3)"
- Display: Slide-in panel from right or modal overlay
- Content: List of cards marked wrong with word + answer pairs
- Layout: Vertical stack with card preview items (p-4, gap-2)
- Each item: Clickable to jump to that card for review
- Clear all button at bottom

### 5. Excel Import Interface

**Upload Section**:
- Dropzone: Large area (min-h-64), dashed border (border-2 border-dashed), rounded-xl
- Icon: Large upload icon (w-16 h-16) centered above text
- Text: "Drag Excel file here or click to browse"
- File input: Hidden, triggered by dropzone click
- Accepted formats note: "Accepts .xlsx, .xls files"

**Preview Section** (After file selected):
- Display: Table preview of first 5 rows
- Columns: Word | Translation | Actions
- Style: Simple bordered table, rounded corners
- Buttons: "Import All" (primary), "Cancel" (secondary)

**Format Instructions**:
- Expandable section with sample Excel format
- Example table showing: Column A = Word, Column B = Translation/Answer
- Requirement: First row should be headers

### 6. Study Session Controls

**Session Start Screen**:
- Center-aligned content in viewport
- Large heading: "Ready to Study?"
- Deck size selector or use all cards
- "Start Session" button (large, prominent)
- "Import Cards" secondary button below

**Session Complete Screen**:
- Celebration visual (icon or emoji)
- Stats summary: Cards studied, Accuracy rate, Wrong answers count
- Actions: "Review Wrong Answers", "Start New Session", "Back to Home"

### 7. Empty States
- No cards state: Friendly illustration placeholder + "Import your first deck" CTA
- No wrong answers: Encouraging message "Perfect! No wrong answers yet"

---

## D. Interaction Patterns

### Card Flip Mechanics
- Trigger: Click anywhere on card
- Animation: Smooth 3D flip (transform-style: preserve-3d)
- Duration: 500ms ease-in-out
- Prevent rapid multiple flips with interaction debounce

### Button Feedback
- All buttons: Active state with subtle scale (scale-95), no transitions longer than 150ms
- Disabled states: Reduced opacity (opacity-50), cursor-not-allowed

### Loading States
- Excel import: Show spinner during processing
- Card fetching: Skeleton card placeholder

### Responsive Behavior
- Mobile: Stack action buttons vertically, reduce card padding to p-6
- Tablet/Desktop: Side-by-side buttons, generous spacing
- All viewports: Maintain card readability as primary concern

---

## Images

**No hero images needed** - This is a focused study application where the flashcard content is the primary visual element.

**Optional supportive graphics**:
- Empty state illustrations (simple, minimal style)
- Success/completion state icon
- Upload dropzone icon (document/upload symbol)

All decorative graphics should be subtle and non-distracting from the learning experience.

---

## Critical Implementation Notes

1. **Card flip is the star interaction** - invest in making this feel premium and smooth
2. **Zero distractions during study** - no unnecessary animations or decorative elements in study mode
3. **Immediate feedback** - button clicks and card flips must feel instant
4. **Keyboard support essential**: Spacebar to flip, Arrow keys to navigate, Number keys to mark right/wrong
5. **Focus on typography hierarchy** - learners need to instantly distinguish questions from answers