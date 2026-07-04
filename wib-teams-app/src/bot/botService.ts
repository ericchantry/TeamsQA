import { BotFrameworkAdapter, TurnContext, TeamsInfo, ConversationReference } from 'botbuilder';
import { Express } from 'express';
import { WibBot } from './WibBot';

// Map of channel/conversation IDs to ConversationReferences for proactive messaging
const conversationReferences: Record<string, ConversationReference> = {};

export const adapter = new BotFrameworkAdapter({
    appId: process.env.MicrosoftAppId,
    appPassword: process.env.MicrosoftAppPassword
});

adapter.onTurnError = async (context, error) => {
    console.error(`\n [onTurnError] unhandled error: ${error}`);
    await context.sendActivity('The bot encountered an error or bug.');
    await context.sendActivity('To continue to run this bot, please fix the bot source code.');
};

const wibBot = new WibBot();

export function setupBotApp(app: Express) {
    app.post('/api/messages', (req, res) => {
        adapter.processActivity(req, res, async (context) => {
            // Store conversation reference for proactive messages
            const reference = TurnContext.getConversationReference(context.activity);
            const channelId = context.activity.channelData?.channel?.id || context.activity.conversation.id;
            conversationReferences[channelId] = reference as ConversationReference;

            await wibBot.run(context);
        });
    });
}

// Function to send proactive messages to a specific channel
export async function notifyChannel(channelId: string, message: string) {
    const reference = conversationReferences[channelId];
    if (reference) {
        await adapter.continueConversation(reference, async (context) => {
            await context.sendActivity(message);
        });
    } else {
        console.warn(`Cannot notify channel ${channelId}, no conversation reference found. The bot must be messaged first to cache the reference in this simplified setup.`);
    }
}
