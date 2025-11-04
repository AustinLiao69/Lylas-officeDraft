import {
  type Flashcard,
  type InsertFlashcard,
  type WrongAnswer,
  type InsertWrongAnswer,
  type User,
  type UpsertUser,
  type Deck,
  type InsertDeck,
  flashcards,
  wrongAnswers,
  users,
  decks,
} from "@shared/schema";
import { db } from "./db";
import { eq, and } from "drizzle-orm";

export interface IStorage {
  // User operations (required for Replit Auth)
  getUser(id: string): Promise<User | undefined>;
  upsertUser(user: UpsertUser): Promise<User>;

  // Decks (card collections)
  getAllDecks(userId: string): Promise<Deck[]>;
  getDeck(id: string, userId: string): Promise<Deck | undefined>;
  createDeck(deck: InsertDeck, userId: string): Promise<Deck>;
  deleteDeck(id: string, userId: string): Promise<void>;

  // Flashcards (all operations now scoped to userId)
  getAllFlashcards(userId: string): Promise<Flashcard[]>;
  getFlashcardsByDeck(deckId: string, userId: string): Promise<Flashcard[]>;
  getFlashcard(id: string, userId: string): Promise<Flashcard | undefined>;
  createFlashcard(flashcard: InsertFlashcard, userId: string): Promise<Flashcard>;
  createFlashcards(flashcardList: InsertFlashcard[], userId: string): Promise<Flashcard[]>;
  deleteAllFlashcards(userId: string): Promise<void>;

  // Wrong Answers (all operations now scoped to userId)
  getAllWrongAnswers(userId: string): Promise<WrongAnswer[]>;
  createWrongAnswer(wrongAnswer: InsertWrongAnswer, userId: string): Promise<WrongAnswer>;
  deleteWrongAnswer(flashcardId: string, userId: string): Promise<void>;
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

  // Decks (card collections)
  async getAllDecks(userId: string): Promise<Deck[]> {
    return await db.select().from(decks).where(eq(decks.userId, userId));
  }

  async getDeck(id: string, userId: string): Promise<Deck | undefined> {
    const result = await db
      .select()
      .from(decks)
      .where(and(eq(decks.id, id), eq(decks.userId, userId)));
    return result[0];
  }

  async createDeck(deck: InsertDeck, userId: string): Promise<Deck> {
    const result = await db
      .insert(decks)
      .values({ ...deck, userId })
      .returning();
    return result[0];
  }

  async deleteDeck(id: string, userId: string): Promise<void> {
    await db.delete(decks).where(and(eq(decks.id, id), eq(decks.userId, userId)));
  }

  // Flashcards (all operations now scoped to userId)
  async getAllFlashcards(userId: string): Promise<Flashcard[]> {
    return await db.select().from(flashcards).where(eq(flashcards.userId, userId));
  }

  async getFlashcardsByDeck(deckId: string, userId: string): Promise<Flashcard[]> {
    return await db
      .select()
      .from(flashcards)
      .where(and(eq(flashcards.deckId, deckId), eq(flashcards.userId, userId)));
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

  async deleteWrongAnswer(flashcardId: string, userId: string): Promise<void> {
    await db.delete(wrongAnswers).where(
      and(eq(wrongAnswers.flashcardId, flashcardId), eq(wrongAnswers.userId, userId))
    );
  }

  async deleteAllWrongAnswers(userId: string): Promise<void> {
    await db.delete(wrongAnswers).where(eq(wrongAnswers.userId, userId));
  }
}

export const storage = new DbStorage();
