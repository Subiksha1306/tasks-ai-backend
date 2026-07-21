import { Document } from "@langchain/core/documents";
import { SupabaseVectorStore } from "@langchain/community/vectorstores/supabase";
import { createClient } from "@supabase/supabase-js";
import { Embeddings } from "@langchain/core/embeddings";
import { pipeline } from "@xenova/transformers";

// Custom Embeddings class using Xenova transformers (runs 100% locally)
class XenovaEmbeddings extends Embeddings {
    private pipelinePromise: Promise<any>;

    constructor() {
        super({});
        // Using all-MiniLM-L6-v2 because it generates 384-dimensional vectors and fits within Render's 512MB RAM limit
        this.pipelinePromise = pipeline("feature-extraction", "Xenova/all-MiniLM-L6-v2");
    }

    async embedDocuments(texts: string[]): Promise<number[][]> {
        return Promise.all(texts.map(text => this.embedQuery(text)));
    }

    async embedQuery(text: string): Promise<number[]> {
        const extractor = await this.pipelinePromise;
        const output = await extractor(text, { pooling: 'mean', normalize: true });
        return Array.from(output.data);
    }
}

export class VectorStoreService {
    private static store: SupabaseVectorStore;

    public static async getStore(): Promise<SupabaseVectorStore> {
        if (!this.store) {
            const client = createClient(
                process.env.SUPABASE_URL!,
                process.env.SUPABASE_SERVICE_ROLE_KEY!
            );

            this.store = new SupabaseVectorStore(new XenovaEmbeddings(), {
                client,
                tableName: "documents",
                queryName: "match_documents",
            });
        }
        return this.store;
    }
}
