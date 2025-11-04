import {
  type Flashcard,
  type InsertFlashcard,
  type WrongAnswer,
  type InsertWrongAnswer,
  flashcards,
  wrongAnswers,
} from "@shared/schema";
import { db } from "./db";
import { eq } from "drizzle-orm";

export interface IStorage {
  // Flashcards
  getAllFlashcards(): Promise<Flashcard[]>;
  getFlashcard(id: string): Promise<Flashcard | undefined>;
  createFlashcard(flashcard: InsertFlashcard): Promise<Flashcard>;
  createFlashcards(flashcardList: InsertFlashcard[]): Promise<Flashcard[]>;
  deleteAllFlashcards(): Promise<void>;

  // Wrong Answers
  getAllWrongAnswers(): Promise<WrongAnswer[]>;
  createWrongAnswer(wrongAnswer: InsertWrongAnswer): Promise<WrongAnswer>;
  deleteAllWrongAnswers(): Promise<void>;
}

export class DbStorage implements IStorage {
  // Flashcards
  async getAllFlashcards(): Promise<Flashcard[]> {
    return await db.select().from(flashcards);
  }

  async getFlashcard(id: string): Promise<Flashcard | undefined> {
    const result = await db.select().from(flashcards).where(eq(flashcards.id, id));
    return result[0];
  }

  async createFlashcard(flashcard: InsertFlashcard): Promise<Flashcard> {
    const result = await db.insert(flashcards).values(flashcard).returning();
    return result[0];
  }

  async createFlashcards(flashcardList: InsertFlashcard[]): Promise<Flashcard[]> {
    if (flashcardList.length === 0) return [];
    const result = await db.insert(flashcards).values(flashcardList).returning();
    return result;
  }

  async deleteAllFlashcards(): Promise<void> {
    await db.delete(flashcards);
  }

  // Wrong Answers
  async getAllWrongAnswers(): Promise<WrongAnswer[]> {
    return await db.select().from(wrongAnswers);
  }

  async createWrongAnswer(wrongAnswer: InsertWrongAnswer): Promise<WrongAnswer> {
    const result = await db.insert(wrongAnswers).values(wrongAnswer).returning();
    return result[0];
  }

  async deleteAllWrongAnswers(): Promise<void> {
    await db.delete(wrongAnswers);
  }
}

export const storage = new DbStorage();
