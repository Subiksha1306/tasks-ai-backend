import { TurnContext, TeamsInfo } from "botbuilder";
import { Document } from "@langchain/core/documents";
import { VectorStoreService } from "./vectorstore";
import { supabaseClient } from "./supabase";

export class IngestionService {
    public static async captureMessage(context: TurnContext) {
        // Only ingest normal chat text
        if (context.activity.type !== 'message' || !context.activity.text) {
            return;
        }

        try {
            // Retrieve identity silently
            let senderEmail = context.activity.from.name || "unknown@domain.com";
            let senderName = context.activity.from.name || "Unknown User";
            try {
                const member = await TeamsInfo.getMember(context, context.activity.from.id);
                senderEmail = member.email || member.userPrincipalName || senderEmail;
                senderName = member.name || senderName;
            } catch (e) {
                // Fallback for emulator where Teams API is unavailable
            }
            const chatId = context.activity.conversation.id;
            const messageId = context.activity.id || Math.random().toString(36).substring(7);
            const timestamp = context.activity.timestamp ? new Date(context.activity.timestamp).toISOString() : new Date().toISOString();
            
            // Clean the text (strip HTML noise if any)
            const rawText = context.activity.text;
            const cleanedText = rawText.replace(/<[^>]*>?/gm, '').trim();

            if (!cleanedText) return;

            const doc = new Document({
                pageContent: cleanedText,
                metadata: {
                    chatId,
                    messageId,
                    senderEmail,
                    senderName,
                    timestamp,
                    messageType: "chat"
                }
            });

            const vectorstore = await VectorStoreService.getStore();
            await vectorstore.addDocuments([doc]);

            // Save the conversation reference for proactive messaging
            const reference = TurnContext.getConversationReference(context.activity);
            await supabaseClient.from('conversation_references').upsert({
                chat_id: chatId,
                reference: reference
            });

            console.log(`[Ingest] Captured message ${messageId} from ${senderEmail}`);
        } catch (error) {
            console.error('Error in IngestionService:', error);
        }
    }
    public static async captureGraphMessages(messages: any[], chatId: string) {
        try {
            const vectorstore = await VectorStoreService.getStore();
            const docs = [];

            for (const msg of messages) {
                // Only index regular text messages, skip system events
                if (msg.messageType !== 'message' || !msg.body || !msg.body.content) continue;

                // Clean HTML content (Graph API returns HTML for Teams messages)
                const rawText = msg.body.content;
                const cleanedText = rawText.replace(/<[^>]*>?/gm, '').trim();

                if (!cleanedText) continue;

                const senderName = msg.from?.user?.displayName || "Unknown User";
                // Note: Graph API messages payload doesn't always include email directly in `from.user`, 
                // but we can use the ID or name. For now we just use the name for the RBAC fallback.
                const senderEmail = msg.from?.user?.id || "unknown@domain.com"; 

                docs.push(new Document({
                    pageContent: cleanedText,
                    metadata: {
                        chatId: msg.chatId || chatId,
                        messageId: msg.id,
                        senderEmail: senderEmail,
                        senderName: senderName,
                        timestamp: msg.createdDateTime,
                        messageType: "chat"
                    }
                }));
            }

            if (docs.length > 0) {
                // Optional: For MemoryVectorStore, we might want to clear it to avoid duplication on every sync
                // But for simplicity, we just add them.
                await vectorstore.addDocuments(docs);
                console.log(`[Ingest] Ingested ${docs.length} historical messages from Graph API.`);
            }
        } catch (e) {
            console.error('[Ingest] Error capturing Graph messages:', e);
        }
    }

    public static async captureRawMessage(text: string, senderName: string, senderEmail: string, chatId: string) {
        try {
            const cleanedText = text.replace(/<[^>]*>?/gm, '').trim();
            if (!cleanedText) return;

            const messageId = Math.random().toString(36).substring(7);
            const timestamp = new Date().toISOString();

            const doc = new Document({
                pageContent: cleanedText,
                metadata: {
                    chatId,
                    messageId,
                    senderEmail,
                    senderName,
                    timestamp,
                    messageType: "chat",
                    source: "powerautomate"
                }
            });

            const vectorstore = await VectorStoreService.getStore();
            await vectorstore.addDocuments([doc]);

            console.log(`[Ingest] Captured Power Automate message from ${senderName}`);
        } catch (error) {
            console.error('Error in captureRawMessage:', error);
        }
    }
}
