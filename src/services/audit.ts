import * as fs from 'fs';
import * as path from 'path';

export class AuditService {
    private static logFile = path.join(process.cwd(), 'audit_log.json');

    public static async logQuery(userEmail: string, question: string, retrievedDocumentIds: string[]) {
        const logEntry = {
            UserEmail: userEmail,
            Question: question,
            RetrievedDocumentIds: retrievedDocumentIds,
            Timestamp: new Date().toISOString(),
            AppID: "NestAIMeetingBot"
        };

        try {
            let logs = [];
            if (fs.existsSync(this.logFile)) {
                const data = fs.readFileSync(this.logFile, 'utf8');
                if (data.trim()) {
                    logs = JSON.parse(data);
                }
            }
            logs.push(logEntry);
            fs.writeFileSync(this.logFile, JSON.stringify(logs, null, 2));
        } catch (error) {
            console.error('Failed to write to audit log', error);
        }
    }
}
