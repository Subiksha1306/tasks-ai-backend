import { TeamsActivityHandler, TurnContext, TeamsInfo, MessageFactory, CardFactory } from 'botbuilder';
import { IngestionService } from './services/ingest';
import { GraphService } from './services/graph';
import { RAGService } from './services/chains';
import { AuditService } from './services/audit';
import { StandupService } from './services/standup';

export class NestAIBot extends TeamsActivityHandler {
    constructor() {
        super();
        
        this.onMessage(async (context, next) => {
            // 0. Intercept Adaptive Card Submits
            if (context.activity.value && context.activity.value.action === 'submitStandup') {
                let senderName = context.activity.from.name || "Unknown User";
                try {
                    const member = await TeamsInfo.getMember(context, context.activity.from.id);
                    senderName = member.name || senderName;
                } catch (e) {}

                await StandupService.saveResponse(
                    senderName,
                    context.activity.value.taskDesc,
                    context.activity.value.taskStatus,
                    context.activity.from.id,
                    context.activity.conversation.tenantId,
                    context.activity.serviceUrl
                );

                await context.sendActivity(`Thanks ${senderName.split(' ')[0]}, your update has been recorded!`);
                await next();
                return;
            }

            // 1. Passive Ingestion (always runs for every captured message)
            await IngestionService.captureMessage(context);

            // Strip mentions so we just get the text of the message
            TurnContext.removeRecipientMention(context.activity);
            const text = context.activity.text ? context.activity.text.trim() : '';

            // 2. Check if the bot was explicitly addressed (has text after removing mentions, or is 1:1 chat)
            if (text) {
                // Add a secret command to manually trigger the Standup Card for testing
                const lowerText = text.toLowerCase();
                if (lowerText.includes('standup') || lowerText.includes('card')) {
                    await context.sendActivity({ attachments: [StandupService.getStandupCard()] });
                    await next();
                    return;
                }

                const connectionName = process.env.NestAIGraphConnectionName || 'NestAIGraphConnection';
                
                try {
                    // Check for an existing token
                    const userTokenClient = context.turnState.get((context.adapter as any).UserTokenClientKey);
                    let tokenResponse: any = null;
                    try {
                        tokenResponse = await userTokenClient.getUserToken(
                            context.activity.from.id,
                            connectionName,
                            context.activity.channelId,
                            null
                        );
                    } catch (e) {
                        console.warn("OAuth failed (likely local testing without Azure Bot Service). Mocking token...");
                    }

                    if (!tokenResponse || !tokenResponse.token) {
                         console.warn("No token found. Bypassing OAuth for local testing...");
                         tokenResponse = { token: "mock-local-token" };
                    }

                    if (tokenResponse && tokenResponse.token) {
                        // We have a token. Resolve user identity via SSO.
                        let userEmail = "unknown@domain.com";
                        try {
                            const member = await TeamsInfo.getMember(context, context.activity.from.id);
                            userEmail = member.email || member.userPrincipalName || userEmail;
                        } catch (e) {
                            userEmail = context.activity.from.name || userEmail;
                        }

                        // Trigger JIT Chat Sync via Graph API to get un-tagged messages
                        await GraphService.syncMeetingChat(context);

                        // Route to RAG pipeline
                        await RAGService.answerQuestion(context, text, userEmail, tokenResponse.token);
                    } else {
                        // No token found -> send Sign-In card
                        const signInResource = await userTokenClient.getSignInResource(
                            connectionName,
                            context.activity,
                            null
                        );
                        const card = CardFactory.oauthCard(
                            connectionName,
                            'Nest AI requires access to your Microsoft Graph account to securely answer questions. Please sign in.',
                            'Sign In',
                            signInResource.signInLink
                        );
                        await context.sendActivity(MessageFactory.attachment(card));
                    }
                } catch (error) {
                    console.error('Error in onMessage logic:', error);
                    await context.sendActivity('I encountered an error trying to process your request.');
                }
            }
            await next();
        });
    }

    protected async handleTeamsSigninVerifyState(context: TurnContext, query: any): Promise<void> {
        const connectionName = process.env.NestAIGraphConnectionName || 'NestAIGraphConnection';
        const magicCode = query.state;
        try {
            const userTokenClient = context.turnState.get((context.adapter as any).UserTokenClientKey);
            const tokenResponse = await userTokenClient.getUserToken(
                context.activity.from.id,
                connectionName,
                context.activity.channelId,
                magicCode
            );
            if (tokenResponse && tokenResponse.token) {
                await context.sendActivity('Authentication successful! I am now ready to assist you. What would you like to know about the meeting?');
            } else {
                await context.sendActivity('Authentication failed to retrieve a token.');
            }
        } catch (error) {
            console.error('Auth error', error);
            await context.sendActivity('Authentication failed. Please try again.');
        }
    }
}
