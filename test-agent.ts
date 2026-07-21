import { TurnContext, ActivityTypes } from 'botbuilder';
import { RAGService } from './src/services/chains';

const ctx = { 
    activity: { 
        conversation: { id: '19:e10f0a79c1724785964e2e341bdeef57@thread.v2' }, 
        type: ActivityTypes.Message 
    }, 
    sendActivity: async (msg: any) => console.log('BOT SAYS:', msg) 
} as unknown as TurnContext;

RAGService.answerQuestion(ctx, 'who was the most active person in the last one week?', 'test', 'test').then(() => {
    console.log("Done");
    process.exit(0);
});
