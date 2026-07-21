import { CardFactory, Attachment } from "botbuilder";
import { supabaseClient } from "./supabase";

export class StandupService {
    // 1. Generate the Adaptive Card
    public static getStandupCard(): Attachment {
        const card = {
            "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
            "type": "AdaptiveCard",
            "version": "1.4",
            "body": [
                {
                    "type": "TextBlock",
                    "text": "Daily Standup",
                    "weight": "Bolder",
                    "size": "Medium"
                },
                {
                    "type": "TextBlock",
                    "text": "Please enter the tasks you have worked on today:",
                    "wrap": true
                },
                {
                    "type": "Input.Text",
                    "id": "taskDesc",
                    "placeholder": "e.g., Working on desktop code editor",
                    "isMultiline": true
                },
                {
                    "type": "TextBlock",
                    "text": "Status:"
                },
                {
                    "type": "Input.ChoiceSet",
                    "id": "taskStatus",
                    "style": "compact",
                    "value": "In Progress",
                    "choices": [
                        { "title": "Completed", "value": "Completed" },
                        { "title": "In Progress", "value": "In Progress" },
                        { "title": "No Update", "value": "No Update" }
                    ]
                }
            ],
            "actions": [
                {
                    "type": "Action.Submit",
                    "title": "Submit Tasks",
                    "data": {
                        "action": "submitStandup"
                    }
                }
            ]
        };
        return CardFactory.adaptiveCard(card);
    }

    // 2. Save the submitted response
    public static async saveResponse(memberName: string, task: string, status: string, userId?: string, tenantId?: string, serviceUrl?: string) {
        try {
            await supabaseClient.from('standups').insert({
                member_name: memberName,
                task: task || "No Update",
                status: status || "No Update",
                user_id: userId,
                tenant_id: tenantId,
                service_url: serviceUrl
            });
            console.log(`[Standup] Saved response for ${memberName}`);
        } catch (error) {
            console.error("[Standup] Error saving response:", error);
        }
    }

    // 3. Generate HTML Email Report for today
    public static async generateDailyReportHtml(): Promise<string> {
        try {
            // Get today's date in YYYY-MM-DD
            const today = new Date().toISOString().split('T')[0];
            
            const { data, error } = await supabaseClient
                .from('standups')
                .select('*')
                .eq('date', today);

            if (error) throw error;

            let html = `
            <h2>Daily Standup Report - ${today}</h2>
            <table border="1" cellpadding="10" cellspacing="0" style="border-collapse: collapse; width: 100%; font-family: Arial, sans-serif;">
                <tr style="background-color: #f2f2f2;">
                    <th>Team Member</th>
                    <th>Task</th>
                    <th>Status</th>
                </tr>
            `;

            if (!data || data.length === 0) {
                html += `<tr><td colspan="3" style="text-align: center;">No updates submitted today.</td></tr>`;
            } else {
                for (const row of data) {
                    html += `
                    <tr>
                        <td>${row.member_name}</td>
                        <td>${row.task}</td>
                        <td>${row.status}</td>
                    </tr>
                    `;
                }
            }

            html += `</table>`;
            return html;

        } catch (error) {
            console.error("[Standup] Error generating report:", error);
            return `<p>Error generating report.</p>`;
        }
    }

    // 4. Generate Markdown Report for Teams Chat
    public static async generateDailyReportMarkdown(): Promise<string> {
        try {
            const today = new Date().toISOString().split('T')[0];
            
            const { data, error } = await supabaseClient
                .from('standups')
                .select('*')
                .eq('date', today);

            if (error) throw error;

            let md = `**Daily Standup Report - ${today}**\n\n`;
            md += `| Team Member | Task | Status |\n`;
            md += `|-------------|------|--------|\n`;

            if (!data || data.length === 0) {
                return `**Daily Standup Report - ${today}**\n\nNo updates submitted today.`;
            } else {
                for (const row of data) {
                    const safeTask = (row.task || "").replace(/\r?\n|\r/g, " ");
                    const safeStatus = (row.status || "").replace(/\r?\n|\r/g, " ");
                    md += `| ${row.member_name} | ${safeTask} | ${safeStatus} |\n`;
                }
            }

            return md;

        } catch (error) {
            console.error("[Standup] Error generating markdown report:", error);
            return `Error generating report.`;
        }
    }

    // 5. Generate Personal Markdown Report for 1:1 Chat
    public static generatePersonalReportMarkdown(task: string, status: string): string {
        const today = new Date().toISOString().split('T')[0];
        let md = `**Your Daily Standup Summary - ${today}**\n\n`;
        md += `Here is the summary of what you submitted today:\n\n`;
        
        const safeTask = (task || "").replace(/\r?\n|\r/g, " ");
        const safeStatus = (status || "").replace(/\r?\n|\r/g, " ");
        
        md += `**Task:** ${safeTask}\n\n`;
        md += `**Status:** ${safeStatus}\n`;

        return md;
    }
}
