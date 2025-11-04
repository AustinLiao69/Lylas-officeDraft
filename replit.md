# Flashcard Learning Application

## Overview

A bilingual (Chinese/English) flashcard learning application designed for efficient vocabulary memorization. The app supports random card drawing, flip-to-reveal functionality, wrong answer tracking, and bulk Excel import capabilities. Built with a focus on clarity and distraction-free learning experiences, it follows Material Design 3 principles optimized for card-based interfaces.

## User Preferences

Preferred communication style: Simple, everyday language.

## System Architecture

### Frontend Architecture

**Framework**: React 18 with TypeScript
- **Routing**: Wouter (lightweight client-side routing)
- **State Management**: TanStack Query (React Query) v5 for server state
- **UI Framework**: Shadcn/ui components built on Radix UI primitives
- **Styling**: Tailwind CSS with custom design tokens
- **Animations**: Framer Motion for card flip animations

**Design System**:
- Based on Material Design 3 principles adapted for learning applications
- Typography: Inter for body text, JetBrains Mono for stats/counters
- Custom CSS variables for theming (light mode focus)
- Responsive breakpoints with mobile-first approach
- Card-centric layout with max-width constraints (max-w-4xl, max-w-2xl)

**Key Pages**:
- Home (`/`): Landing page displaying card count and navigation
- Study (`/study`): Main learning interface with card flipping and progress tracking
- Import (`/import`): Excel file upload and preview interface

**Component Architecture**:
- Reusable UI components in `client/src/components/ui/` (Shadcn/ui)
- Feature components: FlashCard, ProgressBar, WrongAnswersPanel
- Atomic design with composition patterns using Radix slots

### Backend Architecture

**Framework**: Express.js with TypeScript
- **Runtime**: Node.js with ES modules
- **API Style**: RESTful JSON endpoints
- **Development**: Vite middleware integration for HMR
- **Build**: esbuild for production bundling

**API Endpoints**:
- `GET /api/flashcards` - Retrieve all flashcards
- `POST /api/flashcards/import` - Bulk create flashcards from Excel
- `GET /api/wrong-answers` - Retrieve wrong answers with joined flashcard data
- `POST /api/wrong-answers` - Mark a flashcard as answered incorrectly
- `DELETE /api/wrong-answers` - Clear all wrong answer records

**Validation**: Zod schemas for runtime type validation, integrated with Drizzle

**Storage Layer**: Abstract `IStorage` interface implemented by `DbStorage` class, enabling future storage backend swaps

### Data Storage

**ORM**: Drizzle ORM with PostgreSQL dialect
- Type-safe queries with full TypeScript inference
- Schema-first approach with `drizzle-zod` integration
- Migration support via `drizzle-kit`

**Database Schema**:

**flashcards** table:
- `id`: UUID primary key (auto-generated)
- `word`: Text field for the question/front of card
- `answer`: Text field for the answer/back of card

**wrong_answers** table:
- `id`: UUID primary key (auto-generated)
- `flashcard_id`: Foreign key reference to flashcards
- `marked_at`: Timestamp with default to current time

**Design Decisions**:
- Simple relational model focused on learning workflow
- UUID primary keys for distributed system compatibility
- Foreign key constraints ensure referential integrity
- Timestamps track when mistakes were made for future analytics

**Connection**: Neon serverless PostgreSQL adapter with WebSocket support for edge/serverless deployments

### External Dependencies

**Database**:
- **Neon Serverless PostgreSQL**: Cloud-hosted PostgreSQL with serverless driver
- Environment variable: `DATABASE_URL` (required)

**Third-Party Libraries**:
- **XLSX** (SheetJS): Client-side Excel file parsing for flashcard import
- **Radix UI**: Headless component primitives (18+ components)
- **Framer Motion**: Animation library for card flip effects
- **TanStack Query**: Async state management and caching
- **Wouter**: Minimal routing solution (~1.2KB)

**UI Component Library**:
- **Shadcn/ui**: Copy-paste component collection (not a package dependency)
- Configured via `components.json` with New York style variant
- Aliases: `@/components`, `@/lib`, `@/hooks`

**Build Tools**:
- **Vite**: Development server and build tool with React plugin
- **esbuild**: Production bundling for server code
- **TypeScript**: Type checking across full stack
- **Tailwind CSS**: Utility-first styling with PostCSS

**Development Tools** (Replit-specific):
- `@replit/vite-plugin-runtime-error-modal`: Error overlay
- `@replit/vite-plugin-cartographer`: Development mapping
- `@replit/vite-plugin-dev-banner`: Development banner

**Design Assets**:
- Google Fonts CDN: Inter and JetBrains Mono font families
- Preconnect optimization for fonts.googleapis.com