import { TurnContext } from "botbuilder";
import { IngestionService } from "./ingest";
import { VectorStoreService } from "./vectorstore";

export class GraphService {
    private static async getAccessToken(tenantId: string): Promise<string | null> {
        const clientId = process.env.MicrosoftAppId;
        const clientSecret = process.env.MicrosoftAppPassword;

        if (!clientId || !clientSecret) {
            console.error("[GraphService] Missing App ID or Secret in environment.");
            return null;
        }

        try {
            const tokenResponse = await fetch(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
                body: new URLSearchParams({
                    client_id: clientId,
                    scope: 'https://graph.microsoft.com/.default',
                    client_secret: clientSecret,
                    grant_type: 'client_credentials'
                })
            });

            if (!tokenResponse.ok) {
                const error = await tokenResponse.text();
                console.error("[GraphService] Failed to get access token:", error);
                return null;
            }

            const data = await tokenResponse.json();
            return data.access_token;
        } catch (e) {
            console.error("[GraphService] Exception getting access token:", e);
            return null;
        }
    }

    public static async syncMeetingChat(context: TurnContext): Promise<boolean> {
        const tenantId = context.activity.conversation.tenantId || process.env.MicrosoftAppTenantId;
        const chatId = context.activity.conversation.id;

        if (!tenantId || !chatId) {
            console.warn("[GraphService] Missing tenantId or chatId to sync messages.");
            return false;
        }

        console.log(`[GraphService] JIT Sync triggered for chat ${chatId} in tenant ${tenantId}`);

        const token = await this.getAccessToken(tenantId);
        if (!token) return false;

        try {
            // Fetch last 50 messages from this specific chat
            const response = await fetch(`https://graph.microsoft.com/v1.0/chats/${chatId}/messages?$top=50`, {
                headers: {
                    'Authorization': `Bearer ${token}`,
                    'Accept': 'application/json'
                }
            });

            if (!response.ok) {
                const errorText = await response.text();
                console.error(`[GraphService] Graph API error (${response.status}):`, errorText);
                return false;
            }

            const data = await response.json();
            const messages = data.value || [];

            console.log(`[GraphService] Downloaded ${messages.length} messages. Ingesting...`);

            // Clear the vector store first to prevent duplicate memory if they ask twice,
            // or just rely on the IDs being overwritten if we were using a real DB.
            // Since MemoryVectorStore is RAM and append-only, we might duplicate.
            // But this is just a PoC.
            const vectorstore = await VectorStoreService.getStore();
            // Actually, we should just ingest them directly. 
            // In a real app we'd check if they already exist, but here we'll just push them.
            
            await IngestionService.captureGraphMessages(messages, chatId);
            console.log(`[GraphService] Sync complete!`);
            return true;

        } catch (e) {
            console.error("[GraphService] Exception fetching Graph messages:", e);
            return false;
        }
    }
}
