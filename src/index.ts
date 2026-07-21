import express from "express";
import { CloudAdapter, ConfigurationServiceClientCredentialFactory, ConfigurationBotFrameworkAuthentication } from "botbuilder";
import { config } from "dotenv";
import { NestAIBot } from "./bot";
import { IngestionService } from "./services/ingest";
import { StandupService } from "./services/standup";
import { supabaseClient } from "./services/supabase";
import cron from "node-cron";

config();

// Create HTTP server
const app = express();
app.use(express.json());

const PORT = process.env.port || process.env.PORT || 8080;
app.listen(PORT, () => {
    console.log(`\nServer listening on port ${PORT}`);
    console.log('\nGet Bot Framework Emulator: https://aka.ms/botframework-emulator');
});

const credentialsFactory = new ConfigurationServiceClientCredentialFactory({
    MicrosoftAppId: process.env.MicrosoftAppId,
    MicrosoftAppPassword: process.env.MicrosoftAppPassword,
    MicrosoftAppType: process.env.MicrosoftAppType,
    MicrosoftAppTenantId: process.env.MicrosoftAppTenantId
});

const botFrameworkAuthentication = new ConfigurationBotFrameworkAuthentication({}, credentialsFactory);
const adapter = new CloudAdapter(botFrameworkAuthentication);

// Catch-all for errors
adapter.onTurnError = async (context, error) => {
    console.error(`\n [onTurnError] unhandled error: ${error}`);
    await context.sendTraceActivity('OnTurnError Trace', `${error}`, 'https://www.botframework.com/schemas/error', 'TurnError');
    await context.sendActivity('The bot encountered an error or bug.');
    await context.sendActivity('To continue to run this bot, please fix the bot source code.');
};

// Create the main dialog/bot.
const bot = new NestAIBot();

// Schedule Daily Standup Card at 5:15 PM IST (Monday - Friday)
cron.schedule('15 17 * * 1-5', async () => {
    console.log("[Cron] Triggering daily standup cards...");
    try {
        const { data, error } = await supabaseClient
            .from('conversation_references')
            .select('reference');

        if (error || !data) {
            console.error("[Cron] Failed to fetch conversation references:", error);
            return;
        }

        for (const row of data) {
            if (row.reference) {
                await adapter.continueConversationAsync(process.env.MicrosoftAppId || "", row.reference as any, async (context) => {
                    await context.sendActivity({ attachments: [StandupService.getStandupCard()] });
                });
            }
        }
        console.log(`[Cron] Standup cards sent to ${data.length} chats.`);
    } catch (e) {
        console.error("[Cron] Error triggering standups:", e);
    }
}, {
    timezone: "Asia/Kolkata"
});

// Schedule Daily Standup Summary at 6:00 PM IST (Monday - Friday)
cron.schedule('0 18 * * 1-5', async () => {
    console.log("[Cron] Triggering daily standup personal summaries...");
    try {
        const today = new Date().toISOString().split('T')[0];
        const { data, error } = await supabaseClient
            .from('standups')
            .select('*')
            .eq('date', today);

        if (error || !data) {
            console.error("[Cron] Failed to fetch standups:", error);
            return;
        }

        let sentCount = 0;
        for (const row of data) {
            if (row.user_id && row.tenant_id && row.service_url) {
                const reportMarkdown = StandupService.generatePersonalReportMarkdown(row.task, row.status);
                
                const conversationParameters = {
                    isGroup: false,
                    bot: { id: process.env.MicrosoftAppId, name: "Tasks" },
                    tenantId: row.tenant_id,
                    members: [{ id: row.user_id }]
                };

                await adapter.createConversationAsync(
                    process.env.MicrosoftAppId || "",
                    "msteams",
                    row.service_url,
                    "",
                    conversationParameters as any,
                    async (context) => {
                        await context.sendActivity(reportMarkdown);
                    }
                );
                sentCount++;
            }
        }
        console.log(`[Cron] Personal standup summaries sent to ${sentCount} users.`);
    } catch (e) {
        console.error("[Cron] Error triggering personal standup summary:", e);
    }
}, {
    timezone: "Asia/Kolkata"
});

// Listen for incoming requests.
app.post('/api/messages', async (req, res) => {
    console.log("\n--- INCOMING TEAMS MESSAGE ---");
    // Route received a request to adapter for processing
    await adapter.process(req, res as any, (context) => bot.run(context));
});

// Power Automate Webhook
app.post('/api/powerautomate', async (req, res) => {
    console.log("\n--- INCOMING POWER AUTOMATE REQUEST ---");
    console.log("Headers:", req.headers);
    console.log("Body:", req.body);
    
    try {
        // Try to parse as raw Teams message object first
        let text = req.body?.text || req.body?.body?.content || req.body?.body?.plainTextContent;
        let chatId = req.body?.chatId;
        let senderName = req.body?.senderName || req.body?.from?.user?.displayName;
        
        if (typeof req.body?.text === 'string' && req.body.text.startsWith('{')) {
            try {
                const parsed = JSON.parse(req.body.text);
                text = parsed.body?.plainTextContent || parsed.body?.content || text;
                senderName = parsed.from?.user?.displayName || senderName;
            } catch (e) {}
        }

        if (!text || !chatId) {
            console.log("-> Rejecting with 400: Missing text or chatId");
            return res.status(400).send("Missing text or chatId");
        }

        // Mock an email if none is provided
        const senderEmail = req.body?.from?.user?.id || "powerautomate@domain.com";

        await IngestionService.captureRawMessage(text, senderName || "Power Automate", senderEmail, chatId);
        
        res.status(200).send("Message captured successfully");
    } catch (e) {
        console.error("Error in Power Automate webhook:", e);
        res.status(500).send("Internal Server Error");
    }
});

// Trigger Daily Standup Adaptive Card
app.post('/api/trigger-standup', async (req, res) => {
    try {
        const { chatId } = req.body;
        if (!chatId) return res.status(400).send("Missing chatId");

        const { data, error } = await supabaseClient
            .from('conversation_references')
            .select('reference')
            .eq('chat_id', chatId)
            .single();

        if (error || !data?.reference) {
            return res.status(404).send("Conversation reference not found for this chat. Make sure the bot has heard a message in this chat first.");
        }

        await adapter.continueConversationAsync(process.env.MicrosoftAppId || "", data.reference as any, async (context) => {
            await context.sendActivity({ attachments: [StandupService.getStandupCard()] });
        });

        res.status(200).send("Card sent");
    } catch (e) {
        console.error("Error triggering standup:", e);
        res.status(500).send("Internal Server Error");
    }
});

// Trigger Daily Standup Summary (Markdown Table) -> Now sends Personal Summaries
app.post('/api/trigger-standup-summary', async (req, res) => {
    try {
        const today = new Date().toISOString().split('T')[0];
        const { data, error } = await supabaseClient
            .from('standups')
            .select('*')
            .eq('date', today);

        if (error || !data) {
            return res.status(500).send("Failed to fetch standups.");
        }

        let sentCount = 0;
        for (const row of data) {
            if (row.user_id && row.tenant_id && row.service_url) {
                const reportMarkdown = StandupService.generatePersonalReportMarkdown(row.task, row.status);
                
                const conversationParameters = {
                    isGroup: false,
                    bot: { id: process.env.MicrosoftAppId, name: "Tasks" },
                    tenantId: row.tenant_id,
                    members: [{ id: row.user_id }]
                };

                await adapter.createConversationAsync(
                    process.env.MicrosoftAppId || "",
                    "msteams",
                    row.service_url,
                    "",
                    conversationParameters as any,
                    async (context) => {
                        await context.sendActivity(reportMarkdown);
                    }
                );
                sentCount++;
            }
        }

        res.status(200).send(`Personal summaries sent to ${sentCount} users.`);
    } catch (e) {
        console.error("Error triggering personal standup summary:", e);
        res.status(500).send("Internal Server Error");
    }
});

// Generate HTML Report
app.get('/api/standup-report', async (req, res) => {
    try {
        const html = await StandupService.generateDailyReportHtml();
        res.status(200).send(html);
    } catch (e) {
        console.error("Error generating report:", e);
        res.status(500).send("Internal Server Error");
    }
});

