import React, { useState, useEffect } from 'react';
import * as microsoftTeams from '@microsoft/teams-js';
import { Button, Input, Title1, Title3, Text, Textarea, Avatar, Card, CardHeader, CardFooter, Badge, Divider } from '@fluentui/react-components';
import { Add24Regular, Checkmark24Regular, ChevronDown24Regular, ChevronRight24Regular, ThumbLike24Regular, ThumbLike24Filled } from '@fluentui/react-icons';
import axios from 'axios';
import { v4 as uuidv4 } from 'uuid';

interface Answer {
    id: string;
    content: string;
    authorName: string;
    createdAt: string;
    votes: number;
    hasVoted: boolean;
}

interface Question {
    id: string;
    title: string;
    details: string;
    authorName: string;
    createdAt: string;
    resolved: boolean;
    answers: Answer[];
}

const Tab: React.FC = () => {
    const [questions, setQuestions] = useState<Question[]>([]);
    const [expandedQuestion, setExpandedQuestion] = useState<string | null>(null);
    const [newQuestionTitle, setNewQuestionTitle] = useState('');
    const [newQuestionDetails, setNewQuestionDetails] = useState('');
    const [newAnswerContent, setNewAnswerContent] = useState('');
    const [isAsking, setIsAsking] = useState(false);

    const [channelId, setChannelId] = useState('');
    const [userId, setUserId] = useState('');
    const [userName, setUserName] = useState('');
    const [userToken, setUserToken] = useState('');

    useEffect(() => {
        microsoftTeams.app.getContext().then((context) => {
            const chId = context.channel?.id || context.chat?.id || 'default-channel';
            setChannelId(chId);

            // Note: In a real app we'd use microsoftTeams.authentication.getAuthToken()
            // to get an AAD token and verify it on the backend.
            // For simplicity here, we simulate getting user details from context.
            const uId = context.user?.id || uuidv4();
            const uName = context.user?.userPrincipalName || 'Anonymous User';
            setUserId(uId);
            setUserName(uName);

            fetchQuestions(chId);
        });
    }, []);

    const fetchQuestions = async (chId: string) => {
        try {
            const res = await axios.get(`/api/channels/${chId}/questions`);
            setQuestions(res.data);
        } catch (e) {
            console.error("Failed to fetch questions", e);
        }
    };

    const handleAskQuestion = async () => {
        if (!newQuestionTitle.trim()) return;

        try {
            await axios.post(`/api/channels/${channelId}/questions`, {
                title: newQuestionTitle,
                details: newQuestionDetails,
                authorId: userId,
                authorName: userName
            });
            setIsAsking(false);
            setNewQuestionTitle('');
            setNewQuestionDetails('');
            fetchQuestions(channelId);
        } catch (e) {
            console.error("Failed to ask question", e);
        }
    };

    const handleAddAnswer = async (questionId: string) => {
        if (!newAnswerContent.trim()) return;
        try {
            await axios.post(`/api/questions/${questionId}/answers`, {
                content: newAnswerContent,
                authorId: userId,
                authorName: userName
            });
            setNewAnswerContent('');
            fetchQuestions(channelId);
        } catch (e) {
            console.error("Failed to add answer", e);
        }
    };

    const handleVote = async (answerId: string, hasVoted: boolean) => {
        try {
            if (hasVoted) {
                await axios.delete(`/api/answers/${answerId}/votes/${userId}`);
            } else {
                await axios.post(`/api/answers/${answerId}/votes`, { userId });
            }
            fetchQuestions(channelId);
        } catch (e) {
            console.error("Failed to vote", e);
        }
    };

    const handleResolve = async (questionId: string) => {
        try {
            await axios.post(`/api/questions/${questionId}/resolve`, {
                userId,
                userName
            });
            fetchQuestions(channelId);
        } catch (e) {
            console.error("Failed to resolve question", e);
        }
    };

    return (
        <div className="fade-in" style={{ padding: '30px', maxWidth: '800px', margin: '0 auto' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '30px' }}>
                <Title1 style={{ color: '#8b9d4e' }}>WIB Q&A</Title1>
                <Button
                    appearance="primary"
                    icon={<Add24Regular />}
                    className="tyler-blue-bg"
                    onClick={() => setIsAsking(!isAsking)}
                >
                    {isAsking ? 'Cancel' : 'Ask a Question'}
                </Button>
            </div>

            {isAsking && (
                <Card className="slide-down" style={{ marginBottom: '20px', backgroundColor: '#2d2d2d' }}>
                    <div style={{ padding: '20px' }}>
                        <Title3 style={{ marginBottom: '15px' }}>New Question</Title3>
                        <Input
                            style={{ width: '100%', marginBottom: '15px' }}
                            placeholder="What is your question?"
                            value={newQuestionTitle}
                            onChange={(e) => setNewQuestionTitle(e.target.value)}
                        />
                        <Textarea
                            style={{ width: '100%', marginBottom: '15px' }}
                            placeholder="Add more details..."
                            rows={4}
                            value={newQuestionDetails}
                            onChange={(e) => setNewQuestionDetails(e.target.value)}
                        />
                        <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                            <Button appearance="primary" className="tyler-blue-bg" onClick={handleAskQuestion}>Post Question</Button>
                        </div>
                    </div>
                </Card>
            )}

            <div style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
                {questions.map((q) => (
                    <Card key={q.id} style={{ backgroundColor: '#2d2d2d', overflow: 'hidden' }}>
                        <CardHeader
                            header={<Title3 style={{ cursor: 'pointer', color: q.resolved ? '#888' : 'white' }} onClick={() => setExpandedQuestion(expandedQuestion === q.id ? null : q.id)}>
                                {expandedQuestion === q.id ? <ChevronDown24Regular style={{ marginRight: '10px', verticalAlign: 'middle' }}/> : <ChevronRight24Regular style={{ marginRight: '10px', verticalAlign: 'middle' }}/>}
                                {q.title}
                            </Title3>}
                            description={<Text size={200} style={{ marginLeft: '34px' }}>Asked by {q.authorName} • {new Date(q.createdAt).toLocaleDateString()}</Text>}
                            action={q.resolved ? <Badge color="success" icon={<Checkmark24Regular />}>Resolved</Badge> : undefined}
                        />

                        {expandedQuestion === q.id && (
                            <div className="slide-down" style={{ padding: '0 20px 20px 34px' }}>
                                {q.details && <Text block style={{ marginBottom: '20px', color: '#ccc' }}>{q.details}</Text>}

                                <Divider style={{ marginBottom: '20px' }} />

                                <Title3 style={{ marginBottom: '15px', color: '#8b9d4e' }}>Answers</Title3>

                                <div style={{ display: 'flex', flexDirection: 'column', gap: '15px', marginBottom: '20px' }}>
                                    {q.answers.length === 0 ? (
                                        <Text italic color="neutralTertiary">No answers yet. Be the first!</Text>
                                    ) : (
                                        q.answers.map(a => (
                                            <div key={a.id} style={{ backgroundColor: '#1f1f1f', padding: '15px', borderRadius: '4px' }}>
                                                <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '10px' }}>
                                                    <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                                                        <Avatar name={a.authorName} size={24} />
                                                        <Text weight="semibold">{a.authorName}</Text>
                                                        <Text size={200} color="neutralTertiary">• {new Date(a.createdAt).toLocaleDateString()}</Text>
                                                    </div>
                                                    <Button
                                                        appearance="transparent"
                                                        icon={a.hasVoted ? <ThumbLike24Filled style={{color: '#8b9d4e'}}/> : <ThumbLike24Regular />}
                                                        onClick={() => handleVote(a.id, a.hasVoted)}
                                                    >
                                                        {a.votes}
                                                    </Button>
                                                </div>
                                                <Text block>{a.content}</Text>
                                            </div>
                                        ))
                                    )}
                                </div>

                                {!q.resolved && (
                                    <>
                                        <div style={{ display: 'flex', gap: '10px', marginBottom: '20px' }}>
                                            <Input
                                                style={{ flex: 1 }}
                                                placeholder="Write an answer..."
                                                value={newAnswerContent}
                                                onChange={(e) => setNewAnswerContent(e.target.value)}
                                            />
                                            <Button appearance="primary" className="tyler-blue-bg" onClick={() => handleAddAnswer(q.id)}>Answer</Button>
                                        </div>

                                        <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                                            <Button
                                                appearance="outline"
                                                icon={<Checkmark24Regular />}
                                                onClick={() => handleResolve(q.id)}
                                                style={{ borderColor: '#8b9d4e', color: '#8b9d4e' }}
                                            >
                                                Mark as Resolved
                                            </Button>
                                        </div>
                                    </>
                                )}
                            </div>
                        )}
                    </Card>
                ))}
            </div>

            <div style={{ marginTop: '40px', paddingBottom: '20px', fontSize: '12px', color: '#666', textAlign: 'center' }}>
                Copyright Eric Chantry 2026
            </div>
        </div>
    );
};

export default Tab;
