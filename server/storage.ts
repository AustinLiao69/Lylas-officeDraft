import {
  type Flashcard,
  type InsertFlashcard,
  type WrongAnswer,
  type InsertWrongAnswer,
  type User,
  type UpsertUser,
  flashcards,
  wrongAnswers,
  users,
} from "@shared/schema";
import { db } from "./db";
import { eq, and } from "drizzle-orm";

export interface IStorage {
  // User operations (required for Replit Auth)
  getUser(id: string): Promise<User | undefined>;
  upsertUser(user: UpsertUser): Promise<User>;

  // Flashcards (all operations now scoped to userId)
  getAllFlashcards(userId: string): Promise<Flashcard[]>;
  getFlashcard(id: string, userId: string): Promise<Flashcard | undefined>;
  createFlashcard(flashcard: InsertFlashcard, userId: string): Promise<Flashcard>;
  createFlashcards(flashcardList: InsertFlashcard[], userId: string): Promise<Flashcard[]>;
  deleteAllFlashcards(userId: string): Promise<void>;

  // Wrong Answers (all operations now scoped to userId)
  getAllWrongAnswers(userId: string): Promise<WrongAnswer[]>;
  createWrongAnswer(wrongAnswer: InsertWrongAnswer, userId: string): Promise<WrongAnswer>;
  deleteAllWrongAnswers(userId: string): Promise<void>;
}

export class DbStorage implements IStorage {
  // User operations (required for Replit Auth)
  async getUser(id: string): Promise<User | undefined> {
    const [user] = await db.select().from(users).where(eq(users.id, id));
    return user;
  }

  async upsertUser(userData: UpsertUser): Promise<User> {
    const [user] = await db
      .insert(users)
      .values(userData)
      .onConflictDoUpdate({
        target: users.id,
        set: {
          ...userData,
          updatedAt: new Date(),
        },
      })
      .returning();
    return user;
  }

  // Flashcards (all operations now scoped to userId)
  async getAllFlashcards(userId: string): Promise<Flashcard[]> {
    return await db.select().from(flashcards).where(eq(flashcards.userId, userId));
  }

  async getFlashcard(id: string, userId: string): Promise<Flashcard | undefined> {
    const result = await db
      .select()
      .from(flashcards)
      .where(and(eq(flashcards.id, id), eq(flashcards.userId, userId)));
    return result[0];
  }

  async createFlashcard(flashcard: InsertFlashcard, userId: string): Promise<Flashcard> {
    const result = await db
      .insert(flashcards)
      .values({ ...flashcard, userId })
      .returning();
    return result[0];
  }

  async createFlashcards(flashcardList: InsertFlashcard[], userId: string): Promise<Flashcard[]> {
    if (flashcardList.length === 0) return [];
    const flashcardsWithUserId = flashcardList.map(fc => ({ ...fc, userId }));
    const result = await db.insert(flashcards).values(flashcardsWithUserId).returning();
    return result;
  }

  async deleteAllFlashcards(userId: string): Promise<void> {
    await db.delete(flashcards).where(eq(flashcards.userId, userId));
  }

  // Wrong Answers (all operations now scoped to userId)
  async getAllWrongAnswers(userId: string): Promise<WrongAnswer[]> {
    return await db.select().from(wrongAnswers).where(eq(wrongAnswers.userId, userId));
  }

  async createWrongAnswer(wrongAnswer: InsertWrongAnswer, userId: string): Promise<WrongAnswer> {
    const result = await db
      .insert(wrongAnswers)
      .values({ ...wrongAnswer, userId })
      .returning();
    return result[0];
  }

  async deleteAllWrongAnswers(userId: string): Promise<void> {
    await db.delete(wrongAnswers).where(eq(wrongAnswers.userId, userId));
  }
}

export const storage = new DbStorage();
