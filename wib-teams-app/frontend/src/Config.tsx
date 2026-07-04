import React, { useState, useEffect } from 'react';
import * as microsoftTeams from '@microsoft/teams-js';
import { Input, Button, Title3, Text, Field } from '@fluentui/react-components';

const Config: React.FC = () => {
    const [confluenceUrl, setConfluenceUrl] = useState('');
    const [confluenceSpace, setConfluenceSpace] = useState('');
    const [confluenceApiKey, setConfluenceApiKey] = useState('');
    const [confluenceEmail, setConfluenceEmail] = useState('');
    const [channelId, setChannelId] = useState('');

    useEffect(() => {
        microsoftTeams.app.getContext().then((context) => {
            const chId = context.channel?.id || context.chat?.id || '';
            setChannelId(chId);
            microsoftTeams.pages.config.setValidityState(true);

            microsoftTeams.pages.config.registerOnSaveHandler(async (saveEvent) => {
                // Here we would typically save to our backend, but since this is called on save,
                // we can let the backend know. For now, we will construct the URL to the tab
                // and append the channelId to it, or rely on context in the Tab.

                // Save config to backend
                try {
                    await fetch(`${window.location.origin}/api/channels/${chId}/config`, {
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json'
                        },
                        body: JSON.stringify({
                            confluenceUrl,
                            confluenceSpace,
                            confluenceApiKey,
                            confluenceEmail
                        })
                    });
                } catch (e) {
                    console.error("Failed to save config", e);
                }

                microsoftTeams.pages.config.setConfig({
                    entityId: "wibQATab",
                    contentUrl: `${window.location.origin}/tab`,
                    suggestedDisplayName: "WIB Q&A",
                    websiteUrl: `${window.location.origin}/tab`
                }).then(() => {
                    saveEvent.notifySuccess();
                });
            });
        });
    }, [confluenceUrl, confluenceSpace, confluenceApiKey, confluenceEmail]);

    return (
        <div className="fade-in" style={{ padding: '20px', maxWidth: '600px', margin: '0 auto' }}>
            <Title3 block style={{ marginBottom: '20px' }}>Configure WIB Q&A</Title3>

            <Text block style={{ marginBottom: '20px' }}>
                Connect your Confluence account so resolved questions can be exported automatically.
            </Text>

            <Field label="Confluence Base URL (e.g. https://your-domain.atlassian.net/wiki)" style={{ marginBottom: '15px' }}>
                <Input value={confluenceUrl} onChange={(e) => setConfluenceUrl(e.target.value)} />
            </Field>

            <Field label="Confluence Space Key (e.g. ENG)" style={{ marginBottom: '15px' }}>
                <Input value={confluenceSpace} onChange={(e) => setConfluenceSpace(e.target.value)} />
            </Field>

            <Field label="Confluence Email" style={{ marginBottom: '15px' }}>
                <Input value={confluenceEmail} onChange={(e) => setConfluenceEmail(e.target.value)} />
            </Field>

            <Field label="Confluence API Token" style={{ marginBottom: '15px' }}>
                <Input type="password" value={confluenceApiKey} onChange={(e) => setConfluenceApiKey(e.target.value)} />
            </Field>

            <div style={{ marginTop: '20px', fontSize: '12px', color: '#888', textAlign: 'center' }}>
                Copyright Eric Chantry 2026
            </div>
        </div>
    );
}

export default Config;
