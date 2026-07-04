import { TeamsActivityHandler, TurnContext, MessageFactory, CardFactory } from 'botbuilder';
import { getDb } from '../db/database';

export class WibBot extends TeamsActivityHandler {
    constructor() {
        super();

        this.onMessage(async (context, next) => {
            const text = context.activity.text ? context.activity.text.trim().toLowerCase() : '';

            // Teams sends the bot mention in the text, we should strip it out usually,
            // but BotBuilder's TeamsActivityHandler handles stripping the @mention of the bot itself sometimes.
            // Let's ensure we get the actual query.
            const query = TurnContext.removeRecipientMention(context.activity) || text;

            if (query) {
                const channelId = context.activity.channelData?.channel?.id || context.activity.conversation.id;

                // Search for matching resolved questions
                const db = await getDb();
                const matchedQuestions = await db.all(
                    `SELECT * FROM Questions
                     WHERE channelId = ? AND resolved = 1 AND title LIKE ? LIMIT 3`,
                    [channelId, `%${query.trim()}%`]
                );

                if (matchedQuestions.length > 0) {
                    // Create Adaptive Card with results
                    const card = CardFactory.adaptiveCard({
                        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
                        "type": "AdaptiveCard",
                        "version": "1.4",
                        "body": [
                            {
                                "type": "TextBlock",
                                "text": "I found some resolved questions that might help:",
                                "weight": "Bolder",
                                "size": "Medium"
                            },
                            ...matchedQuestions.map(q => ({
                                "type": "TextBlock",
                                "text": `- **${q.title}**\n${q.confluencePageId ? `[View in Confluence](${q.confluencePageId})` : 'Check the Q&A Tab for details.'}`,
                                "wrap": true
                            })),
                            {
                                "type": "TextBlock",
                                "text": "If these don't help, you can post your question in the WIB Q&A Tab.",
                                "wrap": true,
                                "spacing": "Medium"
                            }
                        ]
                    });

                    await context.sendActivity({ attachments: [card] });
                } else {
                    await context.sendActivity("I couldn't find any matching resolved questions. Please post your question in the WIB Q&A Tab!");
                }
            }

            await next();
        });
    }
}
