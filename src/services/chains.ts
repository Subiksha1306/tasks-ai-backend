import { ChatGroq } from "@langchain/groq";
import { VectorStoreService } from "./vectorstore";
import { TurnContext } from "botbuilder";
import { AuditService } from "./audit";
import { supabaseClient } from "./supabase";

export class RAGService {
    public static async answerQuestion(context: TurnContext, question: string, userEmail: string, token: string) {
        try {
            const llm = new ChatGroq({
                apiKey: process.env.GROQ_API_KEY || "",
                model: process.env.GROQ_MODEL || "mixtral-8x7b-32768",
                temperature: 0
            });

            const chatId = context.activity.conversation.id;

            console.log(`[Agent] Processing query: ${question}`);

            // 1. Fetch Standup Database Context
            console.log("[Agent] Fetching Standup Database Records...");
            const { data: standups } = await supabaseClient.from('standups').select('*').order('created_at', { ascending: false }).limit(50);
            let standupContext = "Standup Database: No updates have been submitted recently.";
            if (standups && standups.length > 0) {
                standupContext = "Recent Standup Updates:\n" + JSON.stringify(standups, null, 2);
            }

            // 2. Fetch Chat Memory Context (Chronological)
            console.log("[Agent] Fetching Chronological Chat Memory...");
            const { data: chatDocs } = await supabaseClient
                .from('documents')
                .select('content, metadata')
                .eq('metadata->>chatId', chatId);
                
            let memoryContext = "Chat History: No relevant chat messages found.";
            if (chatDocs && chatDocs.length > 0) {
                // Sort by timestamp descending (newest first)
                chatDocs.sort((a, b) => new Date(b.metadata.timestamp).getTime() - new Date(a.metadata.timestamp).getTime());
                // Take top 40 most recent, then reverse so it reads chronologically
                const recentDocs = chatDocs.slice(0, 40).reverse();
                memoryContext = "Recent Chat Messages (Chronological):\n" + recentDocs.map(d => `[${d.metadata.timestamp}] ${d.metadata.senderName}: ${d.content}`).join('\n\n');
            }

            const contextText = `${standupContext}\n\n${memoryContext}`;

            // 3. Generate response
            console.log("[Agent] Generating final answer...");
            const finalResponse = await llm.invoke([
                ["system", `You are Nest AI, an incredibly smart agentic meeting assistant. Answer the user's question directly based on the following context. The context contains both recent daily standup task records and relevant past chat messages. If the context does not contain sufficient information, state that explicitly.\n\nContext:\n${contextText}`],
                ["human", question]
            ]);
            
            const finalAnswer = finalResponse.content.toString();

            // 4. Audit Logging
            await AuditService.logQuery(userEmail, question, ["full-context-execution"]);

            // 5. Send reply
            await context.sendActivity(finalAnswer);

        } catch (error: any) {
            console.error('Error in Agent chain:', error);
            await context.sendActivity('I encountered an error while analyzing the request. Details: ' + error.message);
        }
    }
}
