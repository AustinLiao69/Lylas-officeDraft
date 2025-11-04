import type { Express } from "express";
import { createServer, type Server } from "http";
import { storage } from "./storage";
import { insertFlashcardSchema, insertWrongAnswerSchema, insertDeckSchema } from "@shared/schema";
import { z } from "zod";
import { db } from "./db";
import { flashcards, wrongAnswers } from "@shared/schema";
import { eq, and } from "drizzle-orm";
import { setupAuth, isAuthenticated } from "./replitAuth";

export async function registerRoutes(app: Express): Promise<Server> {
  // Setup authentication
  await setupAuth(app);

  // Auth endpoint - get current user
  app.get("/api/auth/user", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const user = await storage.getUser(userId);
      res.json(user);
    } catch (error) {
      console.error("Error fetching user:", error);
      res.status(500).json({ message: "Failed to fetch user" });
    }
  });

  // ===== DECK ROUTES =====
  
  // Get all decks for current user
  app.get("/api/decks", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const allDecks = await storage.getAllDecks(userId);
      res.json(allDecks);
    } catch (error) {
      res.status(500).json({ error: "Failed to fetch decks" });
    }
  });

  // Create a new deck
  app.post("/api/decks", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const deck = insertDeckSchema.parse(req.body);
      const created = await storage.createDeck(deck, userId);
      res.json(created);
    } catch (error) {
      if (error instanceof z.ZodError) {
        return res.status(400).json({ error: "Invalid deck data", details: error.errors });
      }
      res.status(500).json({ error: "Failed to create deck" });
    }
  });

  // Delete a deck
  app.delete("/api/decks/:id", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      await storage.deleteDeck(req.params.id, userId);
      res.json({ success: true });
    } catch (error) {
      res.status(500).json({ error: "Failed to delete deck" });
    }
  });

  // Get flashcards by deck
  app.get("/api/decks/:id/flashcards", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const cards = await storage.getFlashcardsByDeck(req.params.id, userId);
      res.json(cards);
    } catch (error) {
      res.status(500).json({ error: "Failed to fetch flashcards" });
    }
  });

  // ===== FLASHCARD ROUTES =====

  // Get all flashcards for current user
  app.get("/api/flashcards", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const allFlashcards = await storage.getAllFlashcards(userId);
      res.json(allFlashcards);
    } catch (error) {
      res.status(500).json({ error: "Failed to fetch flashcards" });
    }
  });

  // Import flashcards from Excel (batch create) for current user
  app.post("/api/flashcards/import", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const schema = z.object({
        flashcards: z.array(insertFlashcardSchema),
      });

      const { flashcards: flashcardList } = schema.parse(req.body);

      if (flashcardList.length === 0) {
        return res.status(400).json({ error: "No flashcards to import" });
      }

      console.log(`Importing ${flashcardList.length} flashcards for user ${userId}`);
      const created = await storage.createFlashcards(flashcardList, userId);
      console.log(`Successfully imported ${created.length} flashcards`);
      res.json({ success: true, count: created.length, flashcards: created });
    } catch (error) {
      console.error("Error importing flashcards:", error);
      if (error instanceof z.ZodError) {
        console.error("Zod validation errors:", error.errors);
        return res.status(400).json({ error: "Invalid flashcard data", details: error.errors });
      }
      res.status(500).json({ error: "Failed to import flashcards", message: error instanceof Error ? error.message : "Unknown error" });
    }
  });

  // Delete all flashcards for current user
  app.delete("/api/flashcards", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      await storage.deleteAllFlashcards(userId);
      res.json({ success: true });
    } catch (error) {
      res.status(500).json({ error: "Failed to delete flashcards" });
    }
  });

  // Get all wrong answers with flashcard details for current user
  app.get("/api/wrong-answers", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const allWrongAnswers = await db
        .select({
          id: wrongAnswers.id,
          flashcardId: wrongAnswers.flashcardId,
          markedAt: wrongAnswers.markedAt,
          flashcard: flashcards,
        })
        .from(wrongAnswers)
        .innerJoin(flashcards, eq(wrongAnswers.flashcardId, flashcards.id))
        .where(
          and(
            eq(wrongAnswers.userId, userId),
            eq(flashcards.userId, userId)
          )
        )
        .orderBy(wrongAnswers.markedAt);

      res.json(allWrongAnswers);
    } catch (error) {
      res.status(500).json({ error: "Failed to fetch wrong answers" });
    }
  });

  // Mark a flashcard as wrong for current user
  app.post("/api/wrong-answers", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const validated = insertWrongAnswerSchema.parse(req.body);

      // Check if flashcard exists and belongs to user
      const flashcard = await storage.getFlashcard(validated.flashcardId, userId);
      if (!flashcard) {
        return res.status(404).json({ error: "Flashcard not found" });
      }

      const wrongAnswer = await storage.createWrongAnswer(validated, userId);
      res.json(wrongAnswer);
    } catch (error) {
      if (error instanceof z.ZodError) {
        return res.status(400).json({ error: "Invalid data", details: error.errors });
      }
      res.status(500).json({ error: "Failed to mark as wrong" });
    }
  });

  // Delete a specific wrong answer for current user
  app.delete("/api/wrong-answers/:flashcardId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      const flashcardId = req.params.flashcardId;
      console.log(`[DELETE wrong-answer] Deleting wrong answer for flashcard ${flashcardId}, user ${userId}`);
      await storage.deleteWrongAnswer(flashcardId, userId);
      console.log(`[DELETE wrong-answer] Successfully deleted wrong answer`);
      res.json({ success: true });
    } catch (error) {
      console.error('[DELETE wrong-answer] Error:', error);
      res.status(500).json({ error: "Failed to delete wrong answer" });
    }
  });

  // Clear all wrong answers for current user
  app.delete("/api/wrong-answers", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user.claims.sub;
      await storage.deleteAllWrongAnswers(userId);
      res.json({ success: true });
    } catch (error) {
      res.status(500).json({ error: "Failed to clear wrong answers" });
    }
  });

  const httpServer = createServer(app);

  return httpServer;
}
