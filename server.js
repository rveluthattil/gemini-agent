import express from 'express';
import cors from 'cors';
import dotenv from 'dotenv';
import fs from 'fs/promises';
import path from 'path';

import * as cheerio from 'cheerio';
import { GoogleGenAI, Type, createPartFromUri } from '@google/genai';
import { toMarkdown } from '@mdgate/visio';
import { OfficeParser } from 'officeparser';

dotenv.config();

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static('public'));

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
const DATA_DIR = path.resolve(process.env.LOCAL_DATA_DIR || './domain_files');
const ALLOWED_SITES = (process.env.INTERNAL_SITES || '').split(',').map(site => site.trim()).filter(Boolean);
const OFFICE_TEXT_EXTENSIONS = new Set(['.docx', '.pptx', '.xlsx', '.odt', '.odp', '.ods', '.odg', '.rtf']);

function getMimeType(filePath) {
    const ext = path.extname(filePath).toLowerCase();
    const map = {
        '.pdf': 'application/pdf',
        '.txt': 'text/plain',
        '.md': 'text/markdown',
        '.csv': 'text/csv',
        '.json': 'application/json',
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.png': 'image/png',
        '.webp': 'image/webp',
        '.mp4': 'video/mp4',
        '.mov': 'video/quicktime',
        '.webm': 'video/webm',
        '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        '.vsd': 'application/vnd.visio'
    };
    return map[ext] || 'application/octet-stream';
}

const ignoredQueryTerms = new Set([
    'a', 'an', 'and', 'any', 'about', 'display', 'file', 'files', 'find', 'for',
    'from', 'get', 'image', 'images', 'in', 'me', 'movie', 'movies', 'of',
    'photo', 'photos', 'picture', 'pictures', 'please', 'search', 'show', 'the',
    'to', 'video', 'videos', 'what', 'which', 'with'
]);

function getSearchQueryTerms(query) {
    return [...new Set(
        (query.match(/[a-z0-9]+/gi) || [])
            .map(term => term.toLowerCase())
            .filter(term => !ignoredQueryTerms.has(term))
    )];
}

function findFilenameMatches(files, query) {
    const queryTerms = getSearchQueryTerms(query);
    return files.flatMap(file => {
        const fileNameTerms = new Set(
            path.basename(file.relativePath, path.extname(file.relativePath))
                .toLowerCase()
                .match(/[a-z0-9]+/g) || []
        );
        const matchedTerms = queryTerms.filter(term => fileNameTerms.has(term));
        return matchedTerms.length
            ? [{
                relativePath: file.relativePath,
                type: file.type,
                evidence: `Filename matches: ${matchedTerms.join(', ')}.`,
                matchedTerms
            }]
            : [];
    });
}

app.get('/api/local-media', (req, res, next) => {
    const relativePath = req.query.path;
    if (typeof relativePath !== 'string' || !relativePath) {
        return res.status(400).json({ error: 'A media file path is required.' });
    }

    const fullPath = path.resolve(DATA_DIR, relativePath);
    const resolvedRelativePath = path.relative(DATA_DIR, fullPath);
    if (
        !resolvedRelativePath ||
        resolvedRelativePath === '..' ||
        resolvedRelativePath.startsWith(`..${path.sep}`) ||
        path.isAbsolute(resolvedRelativePath)
    ) {
        return res.status(403).json({ error: 'Access denied.' });
    }

    const mimeType = getMimeType(fullPath);
    if (!mimeType.startsWith('image/') && !mimeType.startsWith('video/')) {
        return res.status(415).json({ error: 'Only image and video files can be displayed.' });
    }

    res.type(mimeType);
    res.sendFile(fullPath, error => {
        if (error) {
            next(error);
        }
    });
});

app.get('/api/local-document', (req, res, next) => {
    const relativePath = req.query.path;
    if (typeof relativePath !== 'string' || !relativePath) {
        return res.status(400).json({ error: 'A document path is required.' });
    }

    const fullPath = path.resolve(DATA_DIR, relativePath);
    const resolvedRelativePath = path.relative(DATA_DIR, fullPath);
    if (
        !resolvedRelativePath ||
        resolvedRelativePath === '..' ||
        resolvedRelativePath.startsWith(`..${path.sep}`) ||
        path.isAbsolute(resolvedRelativePath)
    ) {
        return res.status(403).json({ error: 'Access denied.' });
    }

    const ext = path.extname(fullPath).toLowerCase();
    const mimeType = getMimeType(fullPath);
    const canPreview = mimeType === 'application/pdf' ||
        mimeType.startsWith('text/') ||
        mimeType === 'application/json' ||
        OFFICE_TEXT_EXTENSIONS.has(ext) ||
        ext === '.vsd';
    if (!canPreview) {
        return res.status(415).json({ error: 'This file type cannot be previewed.' });
    }

    if (OFFICE_TEXT_EXTENSIONS.has(ext) || ext === '.vsd') {
        const getExtractedText = async () => {
            if (ext === '.vsd') {
                return toMarkdown(new Uint8Array(await fs.readFile(fullPath)));
            }
            const document = await OfficeParser.parseOffice(fullPath);
            return (await document.to('text')).value;
        };

        getExtractedText()
            .then(text => res.type('text/plain').send(text))
            .catch(next);
        return;
    }

    res.type(mimeType);
    res.sendFile(fullPath, error => {
        if (error) {
            next(error);
        }
    });
});

async function walkDirectory(dir, baseDir = dir) {
    let results = [];
    const list = await fs.readdir(dir, { withFileTypes: true });
    for (const file of list) {
        const fullPath = path.join(dir, file.name);
        if (file.isDirectory()) {
            results = results.concat(await walkDirectory(fullPath, baseDir));
        } else {
            results.push({
                relativePath: path.relative(baseDir, fullPath),
                type: getMimeType(fullPath),
            });
        }
    }
    return results;
}

async function listLocalFiles() {
   try {
    await fs.mkdir(DATA_DIR, { recursive: true });
    const files = await walkDirectory(DATA_DIR);
    return { files };
   } catch (error) {
    return { error: `Failed to list directory ${error.message}` };
   }
}

async function searchLocalFiles({ query }) {
    const fileList = await listLocalFiles();
    if (fileList.error) {
        throw new Error(fileList.error);
    }

    const searchableFiles = fileList.files.filter(file => {
        const ext = path.extname(file.relativePath).toLowerCase();
        return file.type.startsWith('text/') ||
            file.type === 'application/json' ||
            file.type === 'application/pdf' ||
            file.type.startsWith('image/') ||
            file.type.startsWith('video/') ||
            OFFICE_TEXT_EXTENSIONS.has(ext) ||
            ext === '.vsd';
    });
    const unsupportedDocuments = fileList.files
        .filter(file => ['.doc', '.ppt', '.xls'].includes(path.extname(file.relativePath).toLowerCase()))
        .map(file => file.relativePath);
    const filenameMatches = findFilenameMatches(searchableFiles, query);
    const searchableFilesByPath = new Map(searchableFiles.map(file => [
        path.normalize(file.relativePath).toLowerCase(),
        file
    ]));
    const uploadedFileNames = [];
    const parts = [
        { text: `Search the contents of these local files for information relevant to this query: "${query}".` },
        { text: 'Return files whose contents or filenames match the query. For every match, give the exact relative file path and relevant text, visual, or filename evidence. If nothing matches, say so.' }
    ];

    try {
        for (const file of searchableFiles) {
            const safePath = path.resolve(DATA_DIR, file.relativePath);
            parts.push({ text: `FILE: ${file.relativePath}` });
            const ext = path.extname(file.relativePath).toLowerCase();

            if (file.type.startsWith('text/') || file.type === 'application/json') {
                const content = await fs.readFile(safePath, 'utf-8');
                parts.push({ text: `CONTENT:\n${content.slice(0, 30000)}` });
                continue;
            }

            if (OFFICE_TEXT_EXTENSIONS.has(ext)) {
                const document = await OfficeParser.parseOffice(safePath);
                const text = await document.to('text');
                parts.push({ text: `CONTENT:\n${text.value}` });
                continue;
            }

            if (ext === '.vsd') {
                const bytes = new Uint8Array(await fs.readFile(safePath));
                const text = await toMarkdown(bytes);
                parts.push({ text: `CONTENT:\n${text}` });
                continue;
            }

            const uploadResult = await ai.files.upload({
                file: safePath,
                config: { mimeType: file.type }
            });
            if (!uploadResult || !uploadResult.name) {
                throw new Error(`Gemini did not return an upload ID for ${file.relativePath}`);
            }
            uploadedFileNames.push(uploadResult.name);

            let fileState = await ai.files.get({ name: uploadResult.name });
            if (!fileState) {
                throw new Error(`Gemini returned no processing status for ${file.relativePath}`);
            }
            while (fileState.state === 'PROCESSING') {
                await new Promise(resolve => setTimeout(resolve, 3000));
                fileState = await ai.files.get({ name: uploadResult.name });
                if (!fileState) {
                    throw new Error(`Gemini returned no processing status for ${file.relativePath}`);
                }
            }

            if (fileState.state === 'FAILED') {
                throw new Error(`Gemini failed to process ${file.relativePath}`);
            }

            if (fileState.state !== 'ACTIVE') {
                throw new Error(`Gemini returned unexpected file state "${fileState.state}" for ${file.relativePath}`);
            }

            if (!uploadResult.uri) {
                throw new Error(`Gemini did not return a file URI for ${file.relativePath}`);
            }
            parts.push(createPartFromUri(uploadResult.uri, file.type));
        }

        if (searchableFiles.length === 0) {
            const note = unsupportedDocuments.length
                ? ` Office documents were not searched: ${unsupportedDocuments.join(', ')}.`
                : '';
            return { answer: `No supported local files were found to search.${note}`, matches: [] };
        }

        const response = await ai.models.generateContent({
            model: 'gemini-3.5-flash-lite',
            contents: [{ role: 'user', parts }],
            config: {
                responseMimeType: 'application/json',
                responseSchema: {
                    type: Type.OBJECT,
                    properties: {
                        answer: { type: Type.STRING },
                        matches: {
                            type: Type.ARRAY,
                            items: {
                                type: Type.OBJECT,
                                properties: {
                                    file: { type: Type.STRING },
                                    evidence: { type: Type.STRING }
                                },
                                required: ['file', 'evidence']
                            }
                        }
                    },
                    required: ['answer', 'matches']
                }
            }
        });
        if (!response.text) {
            throw new Error('Gemini returned no content-search results.');
        }

        const searchResult = JSON.parse(response.text);
        if (typeof searchResult.answer !== 'string' || !Array.isArray(searchResult.matches)) {
            throw new Error('Gemini returned an invalid content-search result.');
        }

        const seenMatches = new Set();
        const modelMatches = searchResult.matches.map(match => {
            if (typeof match.file !== 'string' || typeof match.evidence !== 'string') {
                throw new Error('Gemini returned a match without a file path and evidence.');
            }

            const file = searchableFilesByPath.get(path.normalize(match.file).toLowerCase());
            if (!file) {
                throw new Error(`Gemini returned an unknown file path: ${match.file}`);
            }

            const key = path.normalize(file.relativePath).toLowerCase();
            if (seenMatches.has(key)) {
                return null;
            }
            seenMatches.add(key);
            return { relativePath: file.relativePath, type: file.type, evidence: match.evidence };
        }).filter(Boolean);

        const matchesByPath = new Map(modelMatches.map(match => [
            path.normalize(match.relativePath).toLowerCase(),
            match
        ]));
        const filenameOnlyMatches = [];
        for (const match of filenameMatches) {
            const key = path.normalize(match.relativePath).toLowerCase();
            if (!matchesByPath.has(key)) {
                matchesByPath.set(key, match);
                filenameOnlyMatches.push(match.relativePath);
            }
        }

        const answer = modelMatches.length === 0 && filenameOnlyMatches.length > 0
            ? `Found files by matching their filenames: ${filenameOnlyMatches.join(', ')}.`
            : `${searchResult.answer}${filenameOnlyMatches.length
                ? `\n\nAlso matched by filename: ${filenameOnlyMatches.join(', ')}.`
                : ''}`;
        const officeNote = unsupportedDocuments.length
            ? `\n\nNot searched (unsupported office formats): ${unsupportedDocuments.join(', ')}.`
            : '';
        return {
            answer: `${answer}${officeNote}`,
            matches: [...matchesByPath.values()].map(({ relativePath, type, evidence }) => ({
                relativePath,
                type,
                evidence
            }))
        };
    } finally {
        for (const name of uploadedFileNames) {
            await ai.files.delete({ name });
        }
    }
}

async function searchInternalWebsite({ url }) {
  try {
    // Enforce domain whitelist
    const isAllowed = ALLOWED_SITES.some(allowed => url.startsWith(allowed));
    if (!isAllowed) {
      return { error: `URL blocked. Only whitelisted internal sites are allowed: ${ALLOWED_SITES.join(', ')}` };
    }

    const response = await fetch(url);
    if (!response.ok) {
      return { error: `HTTP ${response.status} when fetching ${url}` };
    }

    const html = await response.text();
    const $ = cheerio.load(html);
    $('script, style, nav, footer').remove();
    const cleanText = $('body').text().replace(/\s+/g, ' ').trim();

    return { url, content: cleanText.slice(0, 20000) };
  } catch (err) {
    return { error: `Failed to fetch internal site ${url}: ${err.message}` };
  }
}

// --- GEMINI FUNCTION DECLARATIONS ---

const agentTools = [
    {
        functionDeclarations: [
            {
                name: 'searchLocalFiles',
                description: 'Searches local text files, PDFs, images, videos, Word and PowerPoint documents, spreadsheets, and Visio drawings for the user query, then returns matching file paths and evidence.',
                parameters: {
                    type: Type.OBJECT,
                    properties: {
                        query: { type: Type.STRING, description: 'The user query to search for in file contents.' }
                    },
                    required: ['query']
                }
            },
            {
                name: 'searchInternalWebsite',
                description: `Fetches and reads text from an internal company website. Whitelisted base urls: ${ALLOWED_SITES.join(', ')}`,
                parameters: {
                    type: Type.OBJECT,
                    properties: {
                        url: { type: Type.STRING, description: 'The full internal URL to fetch.'}
                    },
                    required: ['url']
                }
            }
        ]
    }
];

// -- API ENDPOINT FOR AGENT CHAT 

app.post('/api/search', async (req, res) => {
    const { query } = req.body;
    if (!query) {
        return res.status(400).json({ error: 'Query is required '});
    }

    const systemInstruction = `You are an internal domain search agent.
    Search local file contents by calling 'searchLocalFiles' exactly once with the user's original query. Present each matching file path and the evidence returned by the tool. A clear filename match is relevant evidence.
    For internal web page queries, use 'searchInternalWebsite'. Do NOT use external public knowledge. Cite exact file paths or internal URLs.
    `;

    let contents = [{ role: 'user', parts: [{ text: query }]}];
    const logs = [];

    try {
        if (/\b(images?|photos?|pictures?)\b/i.test(query)) {
            const fileList = await listLocalFiles();
            if (fileList.error) {
                throw new Error(fileList.error);
            }

            const queryTerms = getSearchQueryTerms(query);
            const imageMatches = findFilenameMatches(fileList.files, query)
                .filter(file => file.type.startsWith('image/'));
            const matchedTerms = new Set(imageMatches.flatMap(file => file.matchedTerms));

            if (queryTerms.length > 0 && queryTerms.every(term => matchedTerms.has(term))) {
                const matches = imageMatches.map(({ relativePath, type, evidence }) => ({
                    relativePath,
                    type,
                    evidence
                }));
                logs.push({ tool: 'searchLocalFiles', args: { query } });
                return res.json({
                    answer: `Found matching images by filename: ${matches.map(file => file.relativePath).join(', ')}.`,
                    matches,
                    images: matches,
                    movies: [],
                    steps: logs
                });
            }
        }

        // Agent reasoning loop (max 6 steps to  prevent infinite loops )
        for(let step = 0; step < 6; step++) {
            const response = await ai.models.generateContent({
                model: 'gemini-3.5-flash-lite',
                contents,
                config: { systemInstruction, tools: agentTools, temperature: 0.2 }
            });

            const functionCalls = response.functionCalls;

            // If no tools are called, the agent has its final answer
            if (!functionCalls || functionCalls.length === 0) {
                return res.json({answer: response.text, steps: logs })
            }

            // Append the model's tool call request to conversation history
            contents.push(response.candidates[0].content);

            // Execute requested tools
            const toolResponses = [];
            for(const call of functionCalls) {
                logs.push({ tool: call.name, args: call.args });
                let result;

                if (call.name === 'searchLocalFiles') {
                    result = await searchLocalFiles(call.args);
                    return res.json({
                        answer: result.answer,
                        matches: result.matches,
                        images: result.matches.filter(file => file.type.startsWith('image/')),
                        movies: result.matches.filter(file => file.type.startsWith('video/')),
                        documents: result.matches.filter(file =>
                            !file.type.startsWith('image/') && !file.type.startsWith('video/')
                        ),
                        steps: logs
                    });
                } else if (call.name === 'searchInternalWebsite') {
                    result = await searchInternalWebsite(call.args)
                } else {
                    result = { error: `Unknown tool: ${call.name}` }
                }

                toolResponses.push({ functionResponse: { name: call.name, response: result }});
            }

            // Feed tool outputs back to Gemini for the next reasoning step
            contents.push({ role: 'user', parts: toolResponses })
        }

        res.json({
            answer: 'Agent reached maximum reasoning steps without finalizing an answer.',
            steps: logs
        });
    } catch (error) {
        console.error('Agent Error', error);
        res.status(500).json({ error: error.message });
    }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
    console.log(`Domain Search Agent running at http://localhost:${PORT}`);
    console.log(`Scanning directory: ${DATA_DIR}`);
});

