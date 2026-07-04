import { Router } from 'express';
import { getDb } from '../db/database';
import { v4 as uuidv4 } from 'uuid';
import { exportToConfluence } from '../services/confluenceService';
import { notifyChannel } from '../bot/botService';

const router = Router();

// Save config
router.post('/channels/:channelId/config', async (req, res) => {
    const { channelId } = req.params;
    const { confluenceUrl, confluenceSpace, confluenceApiKey, confluenceEmail } = req.body;
    try {
        const db = await getDb();
        await db.run(
            `INSERT INTO Channels (id, confluenceUrl, confluenceSpace, confluenceApiKey, confluenceEmail)
             VALUES (?, ?, ?, ?, ?)
             ON CONFLICT(id) DO UPDATE SET
             confluenceUrl=excluded.confluenceUrl,
             confluenceSpace=excluded.confluenceSpace,
             confluenceApiKey=excluded.confluenceApiKey,
             confluenceEmail=excluded.confluenceEmail`,
            [channelId, confluenceUrl, confluenceSpace, confluenceApiKey, confluenceEmail]
        );
        res.status(200).send({ success: true });
    } catch (error) {
        console.error(error);
        res.status(500).send({ error: 'Failed to save config' });
    }
});

// Get questions for a channel
router.get('/channels/:channelId/questions', async (req, res) => {
    const { channelId } = req.params;
    const userId = req.headers['x-user-id'] || req.query.userId || 'default'; // In a real app, this comes from auth middleware

    try {
        const db = await getDb();
        const questions = await db.all(
            `SELECT * FROM Questions WHERE channelId = ? ORDER BY createdAt DESC`,
            [channelId]
        );

        for (const q of questions) {
            const answers = await db.all(
                `SELECT a.*, COUNT(v.id) as votes, SUM(CASE WHEN v.userId = ? THEN 1 ELSE 0 END) as hasVoted
                 FROM Answers a
                 LEFT JOIN Votes v ON a.id = v.answerId
                 WHERE a.questionId = ?
                 GROUP BY a.id
                 ORDER BY votes DESC, a.createdAt ASC`,
                [userId, q.id]
            );
            q.answers = answers.map(a => ({ ...a, hasVoted: a.hasVoted > 0 }));
        }

        res.json(questions);
    } catch (error) {
        console.error(error);
        res.status(500).send({ error: 'Failed to fetch questions' });
    }
});

// Add a question
router.post('/channels/:channelId/questions', async (req, res) => {
    const { channelId } = req.params;
    const { title, details, authorId, authorName } = req.body;
    const id = uuidv4();

    try {
        const db = await getDb();
        await db.run(
            `INSERT INTO Questions (id, channelId, title, details, authorId, authorName) VALUES (?, ?, ?, ?, ?, ?)`,
            [id, channelId, title, details, authorId, authorName]
        );

        // Notify group chat via bot
        await notifyChannel(channelId, `New question from ${authorName}: **${title}**`);

        res.status(201).json({ id });
    } catch (error) {
        console.error(error);
        res.status(500).send({ error: 'Failed to create question' });
    }
});

// Add an answer
router.post('/questions/:questionId/answers', async (req, res) => {
    const { questionId } = req.params;
    const { content, authorId, authorName } = req.body;
    const id = uuidv4();

    try {
        const db = await getDb();
        await db.run(
            `INSERT INTO Answers (id, questionId, content, authorId, authorName) VALUES (?, ?, ?, ?, ?)`,
            [id, questionId, content, authorId, authorName]
        );
        res.status(201).json({ id });
    } catch (error) {
        console.error(error);
        res.status(500).send({ error: 'Failed to create answer' });
    }
});

// Vote
router.post('/answers/:answerId/votes', async (req, res) => {
    const { answerId } = req.params;
    const { userId } = req.body;
    const id = uuidv4();

    try {
        const db = await getDb();
        await db.run(
            `INSERT INTO Votes (id, answerId, userId) VALUES (?, ?, ?)`,
            [id, answerId, userId]
        );
        res.status(201).json({ id });
    } catch (error) {
        console.error(error);
        res.status(500).send({ error: 'Failed to vote' });
    }
});

// Unvote
router.delete('/answers/:answerId/votes/:userId', async (req, res) => {
    const { answerId, userId } = req.params;

    try {
        const db = await getDb();
        await db.run(
            `DELETE FROM Votes WHERE answerId = ? AND userId = ?`,
            [answerId, userId]
        );
        res.status(200).send({ success: true });
    } catch (error) {
        console.error(error);
        res.status(500).send({ error: 'Failed to remove vote' });
    }
});

// Resolve a question
router.post('/questions/:questionId/resolve', async (req, res) => {
    const { questionId } = req.params;
    const { userId, userName } = req.body;

    try {
        const db = await getDb();

        // 1. Mark as resolved
        await db.run(`UPDATE Questions SET resolved = 1 WHERE id = ?`, [questionId]);

        // 2. Fetch data for Confluence export
        const question = await db.get(`SELECT * FROM Questions WHERE id = ?`, [questionId]);
        if (!question) return res.status(404).send('Question not found');

        const channel = await db.get(`SELECT * FROM Channels WHERE id = ?`, [question.channelId]);

        const answers = await db.all(
            `SELECT a.*, COUNT(v.id) as votes
             FROM Answers a LEFT JOIN Votes v ON a.id = v.answerId
             WHERE a.questionId = ? GROUP BY a.id ORDER BY votes DESC`,
            [questionId]
        );

        // 3. Export to Confluence
        if (channel && channel.confluenceUrl && channel.confluenceApiKey) {
            await exportToConfluence(channel, question, answers);
            // Notify chat
            await notifyChannel(question.channelId, `The question **${question.title}** has been resolved and saved to Confluence by ${userName}.`);
        } else {
            // Notify chat without confluence
            await notifyChannel(question.channelId, `The question **${question.title}** has been marked resolved by ${userName}. (Confluence not configured).`);
        }

        res.status(200).send({ success: true });
    } catch (error) {
        console.error(error);
        res.status(500).send({ error: 'Failed to resolve question' });
    }
});

export default router;
