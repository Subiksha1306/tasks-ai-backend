# Nest AI - Meeting Assistant (Proof of Concept)

## 📌 Project Overview
Nest AI is an intelligent Microsoft Teams Meeting Assistant designed to ingest meeting chats in real-time and use an LLM (Large Language Model) to answer contextual questions about decisions, schedules, and action items discussed by the team.

This project is currently in a **Proof of Concept (PoC)** phase, running locally and tunneling to Microsoft Teams via Ngrok.

## 🛠️ Technology Stack
*   **Language:** TypeScript & Node.js
*   **Teams Integration:** Microsoft Bot Framework SDK (BotBuilder v4)
*   **AI Orchestration:** LangChain.js
*   **LLM Provider:** Groq (Llama-3 model)
*   **Embeddings:** OpenAI Embeddings
*   **Vector Database:** LangChain `MemoryVectorStore` (Temporary RAM storage)
*   **Local Networking:** Ngrok

## 🚀 Current Architecture & Flow
1. **Message Interception**: The bot is added to a Microsoft Teams chat. It listens for messages via its Bot Framework `/api/messages` endpoint.
2. **Real-Time Ingestion**: `IngestionService` strips HTML formatting and packages the text, sender email, and timestamp into a Document.
3. **Memory Storage**: The document is embedded and saved into the `MemoryVectorStore`.
4. **RAG Pipeline**: When a user asks a question, `RAGService` searches the Vector Database for context, injects it into a prompt, and queries the Groq LLM to generate an answer.

## 🛑 Current Limitations (IT Security Block)
Currently, the bot **only remembers messages where it is explicitly `@mentioned`**.
*   **The Cause:** Microsoft Teams aggressively filters un-tagged messages for privacy.
*   **The Attempted Fix:** We implemented Resource-Specific Consent (RSC) via the `Chat.Read.Chat` permission and a Just-In-Time (JIT) Graph API sync.
*   **The Block:** The organization's IT Administrator (`techxle.com`) has strictly disabled custom apps from requesting chat-level permissions without global admin approval. The JIT sync fails with a `403 Forbidden` error.

## ⏭️ Next Steps / Future Roadmap
To make this bot production-ready and bypass the IT limitations, the following architecture changes are required for the next developer/session:

1. **Implement Delegated OAuth Login (The Bypass):** 
   Since Application permissions are blocked, the bot must use **Delegated Permissions**. We need to build a custom OAuth flow where the bot sends a "Log In" card to the user. Once the user authenticates, the bot securely uses their personal access token to read the chat history on their behalf.
2. **Cloud Hosting Deployment:** 
   Move the Node.js server from local `ngrok` to a permanent cloud host like **Azure App Service** or **Render**.
3. **Persistent Vector Database:** 
   Replace `MemoryVectorStore` with a production-ready database (e.g., Azure AI Search, Pinecone, or Supabase) so memory persists across server restarts.
4. **Update Azure AD Registration:**
   The `MicrosoftAppId` in Azure AD will need a Redirect URI configured for the OAuth flow, and the `Chat.Read` delegated API permission added.
