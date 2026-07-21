import { ConfigurationServiceClientCredentialFactory, ConfigurationBotFrameworkAuthentication, CloudAdapter } from "botbuilder";
import { config } from "dotenv";
import { StandupService } from "./src/services/standup";
import { supabaseClient } from "./src/services/supabase";

config();

const credentialsFactory = new ConfigurationServiceClientCredentialFactory({
    MicrosoftAppId: process.env.MicrosoftAppId,
    MicrosoftAppPassword: process.env.MicrosoftAppPassword,
    MicrosoftAppType: process.env.MicrosoftAppType,
    MicrosoftAppTenantId: process.env.MicrosoftAppTenantId
});

const botFrameworkAuthentication = new ConfigurationBotFrameworkAuthentication({}, credentialsFactory);
const adapter = new CloudAdapter(botFrameworkAuthentication);

async function testTrigger() {
    console.log("[Test] Triggering daily standup cards immediately...");
    try {
        const { data, error } = await supabaseClient
            .from('conversation_references')
            .select('reference');

        if (error || !data) {
            console.error("[Test] Failed to fetch conversation references:", error);
            return;
        }

        for (const row of data) {
            if (row.reference) {
                await adapter.continueConversationAsync(process.env.MicrosoftAppId || "", row.reference as any, async (context) => {
                    await context.sendActivity({ attachments: [StandupService.getStandupCard()] });
                });
            }
        }
        console.log(`[Test] SUCCESS! Standup cards forcefully sent to ${data.length} chats.`);
    } catch (e) {
        console.error("[Test] Error triggering standups:", e);
    }
    process.exit(0);
}

testTrigger();
