import axios from 'axios';

export async function exportToConfluence(channel: any, question: any, answers: any[]) {
    const { confluenceUrl, confluenceSpace, confluenceApiKey, confluenceEmail } = channel;

    // Clean URL
    const baseUrl = confluenceUrl.endsWith('/') ? confluenceUrl.slice(0, -1) : confluenceUrl;

    const authHeader = `Basic ${Buffer.from(`${confluenceEmail}:${confluenceApiKey}`).toString('base64')}`;

    const sortedAnswers = answers.sort((a, b) => b.votes - a.votes);

    let contentHtml = `
        <h2>${question.title}</h2>
        <p><strong>Asked by:</strong> ${question.authorName}</p>
        <p><strong>Details:</strong> ${question.details || 'N/A'}</p>
        <hr />
        <h3>Answers</h3>
    `;

    if (sortedAnswers.length === 0) {
        contentHtml += `<p>No answers provided.</p>`;
    } else {
        sortedAnswers.forEach((ans) => {
            contentHtml += `
                <div style="margin-bottom: 20px; padding: 10px; border-left: 4px solid #8b9d4e; background-color: #f9f9f9;">
                    <p><strong>${ans.authorName}</strong> (${ans.votes} votes)</p>
                    <p>${ans.content}</p>
                </div>
            `;
        });
    }

    const payload = {
        title: `Q&A: ${question.title}`,
        type: 'page',
        space: {
            key: confluenceSpace
        },
        body: {
            storage: {
                value: contentHtml,
                representation: 'storage'
            }
        }
    };

    try {
        const response = await axios.post(`${baseUrl}/rest/api/content`, payload, {
            headers: {
                'Authorization': authHeader,
                'Content-Type': 'application/json'
            }
        });

        console.log(`Successfully exported question to Confluence page ${response.data.id}`);
        return response.data;
    } catch (error) {
        console.error('Failed to export to Confluence:', error);
        throw error;
    }
}
