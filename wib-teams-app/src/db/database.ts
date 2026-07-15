import sqlite3 from 'sqlite3';
import { open, Database } from 'sqlite';
import path from 'path';

// Use DB_PATH from env if available (e.g. for Render persistent disk like /data/wib_data.sqlite)
const dbPath = process.env.DB_PATH || path.resolve(__dirname, '../../wib_data.sqlite');

let dbInstance: Database | null = null;

export async function getDb(): Promise<Database> {
    if (dbInstance) {
        return dbInstance;
    }

    dbInstance = await open({
        filename: dbPath,
        driver: sqlite3.Database
    });

    await initializeDatabase(dbInstance);

    return dbInstance;
}

async function initializeDatabase(db: Database) {
    await db.exec(`
        CREATE TABLE IF NOT EXISTS Channels (
            id TEXT PRIMARY KEY,
            confluenceUrl TEXT,
            confluenceSpace TEXT,
            confluenceApiKey TEXT,
            confluenceEmail TEXT
        );

        CREATE TABLE IF NOT EXISTS Questions (
            id TEXT PRIMARY KEY,
            channelId TEXT,
            authorName TEXT,
            authorId TEXT,
            title TEXT,
            details TEXT,
            createdAt DATETIME DEFAULT CURRENT_TIMESTAMP,
            resolved BOOLEAN DEFAULT 0,
            confluencePageId TEXT,
            FOREIGN KEY (channelId) REFERENCES Channels(id)
        );

        CREATE TABLE IF NOT EXISTS Answers (
            id TEXT PRIMARY KEY,
            questionId TEXT,
            authorName TEXT,
            authorId TEXT,
            content TEXT,
            createdAt DATETIME DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (questionId) REFERENCES Questions(id)
        );

        CREATE TABLE IF NOT EXISTS Votes (
            id TEXT PRIMARY KEY,
            answerId TEXT,
            userId TEXT,
            FOREIGN KEY (answerId) REFERENCES Answers(id),
            UNIQUE(answerId, userId)
        );
    `);
}
