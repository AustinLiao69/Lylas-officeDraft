import type { Express } from "express";
import { createServer, type Server } from "http";
import { storage } from "./storage";
import { insertFlashcardSchema, insertWrongAnswerSchema } from "@shared/schema";
import { z } from "zod";
import { db } from "./db";
import { flashcards, wrongAnswers } from "@shared/schema";
import { eq } from "drizzle-orm";

export async function registerRoutes(app: Express): Promise<Server> {
  // Get all flashcards
  app.get("/api/flashcards", async (_req, res) => {
    try {
      const allFlashcards = await storage.getAllFlashcards();
      res.json(allFlashcards);
    } catch (error) {
      res.status(500).json({ error: "Failed to fetch flashcards" });
    }
  });

  // Import flashcards from Excel (batch create)
  app.post("/api/flashcards/import", async (req, res) => {
    try {
      const schema = z.object({
        flashcards: z.array(insertFlashcardSchema),
      });

      const { flashcards: flashcardList } = schema.parse(req.body);

      if (flashcardList.length === 0) {
        return res.status(400).json({ error: "No flashcards to import" });
      }

      const created = await storage.createFlashcards(flashcardList);
      res.json({ success: true, count: created.length, flashcards: created });
    } catch (error) {
      if (error instanceof z.ZodError) {
        return res.status(400).json({ error: "Invalid flashcard data", details: error.errors });
      }
      res.status(500).json({ error: "Failed to import flashcards" });
    }
  });

  // Get all wrong answers with flashcard details
  app.get("/api/wrong-answers", async (_req, res) => {
    try {
      const allWrongAnswers = await db
        .select({
          id: wrongAnswers.id,
          flashcardId: wrongAnswers.flashcardId,
          markedAt: wrongAnswers.markedAt,
          flashcard: flashcards,
        })
        .from(wrongAnswers)
        .innerJoin(flashcards, eq(wrongAnswers.flashcardId, flashcards.id))
        .orderBy(wrongAnswers.markedAt);

      res.json(allWrongAnswers);
    } catch (error) {
      res.status(500).json({ error: "Failed to fetch wrong answers" });
    }
  });

  // Mark a flashcard as wrong
  app.post("/api/wrong-answers", async (req, res) => {
    try {
      const validated = insertWrongAnswerSchema.parse(req.body);

      // Check if flashcard exists
      const flashcard = await storage.getFlashcard(validated.flashcardId);
      if (!flashcard) {
        return res.status(404).json({ error: "Flashcard not found" });
      }

      const wrongAnswer = await storage.createWrongAnswer(validated);
      res.json(wrongAnswer);
    } catch (error) {
      if (error instanceof z.ZodError) {
        return res.status(400).json({ error: "Invalid data", details: error.errors });
      }
      res.status(500).json({ error: "Failed to mark as wrong" });
    }
  });

  // Clear all wrong answers
  app.delete("/api/wrong-answers", async (_req, res) => {
    try {
      await storage.deleteAllWrongAnswers();
      res.json({ success: true });
    } catch (error) {
      res.status(500).json({ error: "Failed to clear wrong answers" });
    }
  });

  const httpServer = createServer(app);

  return httpServer;
}
