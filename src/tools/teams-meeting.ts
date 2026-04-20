import { z } from 'zod';
import {
  resolveMeeting,
  listMeetingTranscripts,
  getMeetingTranscript,
  getTranscriptContent,
  pickTranscript,
  listChats,
  pickChat,
} from '../graph/teams.js';
import { ok, fail } from './results.js';
import { requireLoggedIn, readThroughGraphCache, GRAPH_CACHE_TTL_MS } from './shared.js';
import { defineTool } from './types.js';
import type { ToolSpec, ToolSuccess } from './types.js';

type GraphHttpErrorLike = {
  statusCode?: unknown;
  status?: unknown;
  code?: unknown;
};

type GraphMeeting = NonNullable<Awaited<ReturnType<typeof resolveMeeting>>>;
type GraphTranscript = Awaited<ReturnType<typeof listMeetingTranscripts>>['transcripts'][number];
type GraphChat = Awaited<ReturnType<typeof listChats>>['chats'][number];

function transcriptUnavailableReason(err: unknown): string | null {
  const details = err as GraphHttpErrorLike | undefined;
  const status = typeof details?.statusCode === 'number' ? details.statusCode : typeof details?.status === 'number' ? details.status : undefined;
  const code = typeof details?.code === 'string' ? details.code : undefined;
  const message = err instanceof Error ? err.message : String(err);

  if (status === 404 || code === 'NotFound' || /\b404\b|not found/i.test(message)) return 'transcription_not_enabled';
  if (status === 403 || code === 'Forbidden' || /\b403\b|forbidden/i.test(message)) return 'no_permission';
  if (status === 410 || code === 'Gone' || /\b410\b|gone/i.test(message)) return 'meeting_expired';
  return null;
}

async function withTranscriptAvailability<T>(message: string, details: Record<string, unknown>, loader: () => Promise<T>) {
  try {
    return await loader();
  } catch (err) {
    const reason = transcriptUnavailableReason(err);
    if (reason) {
      return ok(message, { available: false, reason, ...details });
    }
    throw err;
  }
}

function isToolSuccess(value: unknown): value is ToolSuccess {
  return typeof value === 'object' && value !== null && 'structuredContent' in value && 'content' in value;
}

function newestTranscript(transcripts: GraphTranscript[]): GraphTranscript | null {
  return [...transcripts].sort((a, b) => {
    const aTime = Date.parse(String(a.createdDateTime ?? ''));
    const bTime = Date.parse(String(b.createdDateTime ?? ''));
    return (Number.isNaN(bTime) ? 0 : bTime) - (Number.isNaN(aTime) ? 0 : aTime);
  })[0] ?? null;
}

async function pickLatestTranscriptId(meetingId: string): Promise<GraphTranscript | null> {
  const listed = await listMeetingTranscripts(meetingId);
  return newestTranscript(listed.transcripts);
}

function normalizedTokens(value: string): string[] {
  return value
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .split(/\s+/)
    .filter(Boolean);
}

function meetingTitleMatches(topic: unknown, query: string): boolean {
  const topicTokens = normalizedTokens(String(topic ?? ''));
  const queryTokens = normalizedTokens(query);
  if (topicTokens.length === 0 || queryTokens.length === 0) return false;
  const topicText = ` ${topicTokens.join(' ')} `;
  const queryText = ` ${queryTokens.join(' ')} `;
  return topicText.includes(queryText) || queryTokens.every((token) => topicTokens.includes(token));
}

async function resolveMeetingFromQuery(query: string, top: number): Promise<{ meeting: GraphMeeting | null; chat?: GraphChat; errors: string[] }> {
  const listed = await listChats(top, 'meeting', false);
  const matches = listed.chats.filter((chat) => meetingTitleMatches(chat.topic, query));
  const errors: string[] = [];

  for (const chat of matches) {
    const joinWebUrl = chat.onlineMeetingInfo?.joinWebUrl;
    if (!joinWebUrl) continue;
    try {
      const meeting = await resolveMeeting(joinWebUrl);
      if (meeting) return { meeting, chat, errors };
    } catch (err) {
      errors.push(err instanceof Error ? err.message : String(err));
    }
  }

  return { meeting: null, chat: matches[0], errors };
}

async function transcriptContentForMeeting(meetingId: string, maxChars?: number): Promise<Record<string, unknown>> {
  try {
    const transcript = await pickLatestTranscriptId(meetingId);
    if (!transcript?.id) {
      return {
        available: false,
        reason: 'no_transcripts',
        meeting_id: meetingId,
      };
    }
    const transcriptId = transcript.id;

    const vttContent = await getTranscriptContent(meetingId, transcriptId);
    const limit = maxChars ?? vttContent.length;
    const safeLimit = Math.max(200, Math.min(limit, 50_000));
    const normalized = vttContent.replace(/\r\n/g, '\n').trim();
    const content = normalized.slice(0, safeLimit);
    return {
      available: true,
      meeting_id: meetingId,
      transcript_id: transcriptId,
      transcript: pickTranscript(transcript),
      format: 'text/vtt',
      content,
      truncated: normalized.length > content.length,
      content_length: normalized.length,
    };
  } catch (err) {
    const reason = transcriptUnavailableReason(err);
    if (reason) {
      return {
        available: false,
        reason,
        meeting_id: meetingId,
      };
    }
    throw err;
  }
}

export const teamsMeetingTools: ToolSpec[] = [
  defineTool({
    name: 'resolve_meeting',
    description:
      'Resolve a Teams meeting joinWebUrl to a meeting ID. Best-effort - may fail if the meeting ' +
      'was not created with a calendar association or has expired. Use the joinWebUrl from get_chat ' +
      'on a meeting chat (chatType=meeting).',
    schema: z
      .object({
        join_web_url: z.string().url(),
      })
      .strict(),
    run: async (params) => {
      await requireLoggedIn();
      const joinWebUrl = params.join_web_url;

      const cacheKey = `meeting:${joinWebUrl}`;
      const meeting = await readThroughGraphCache(cacheKey, GRAPH_CACHE_TTL_MS, () => resolveMeeting(joinWebUrl));

      if (!meeting) {
        return fail(
          'MEETING_NOT_RESOLVABLE',
          'No meeting found for the provided joinWebUrl. The meeting may have expired or was created without calendar association.',
          {
            join_web_url: joinWebUrl,
          },
        );
      }

      return ok('Meeting resolved.', {
        meeting_id: meeting.id,
        subject: meeting.subject,
        start_at: meeting.startDateTime,
        end_at: meeting.endDateTime,
        join_web_url: meeting.joinWebUrl,
        chat_info: meeting.chatInfo,
      });
    },
  }),
  defineTool({
    name: 'list_meeting_transcripts',
    description:
      'List transcripts for a Teams meeting. Returns transcript metadata (not content). ' +
      'If transcription was not enabled or the meeting expired, returns available=false with a reason ' +
      'instead of throwing an error.',
    schema: z
      .object({
        meeting_id: z.string().min(1),
      })
      .strict(),
    run: async (params) => {
      await requireLoggedIn();
      const meetingId = params.meeting_id;

      const cacheKey = `transcripts:${meetingId}`;
      const unavailable = await withTranscriptAvailability('Transcripts not available.', { meeting_id: meetingId }, () =>
        readThroughGraphCache(cacheKey, GRAPH_CACHE_TTL_MS, () => listMeetingTranscripts(meetingId)),
      );
      if (isToolSuccess(unavailable)) return unavailable;

      const result = unavailable;

      const transcripts = result.transcripts.map((t) => pickTranscript(t));
      return ok(`${transcripts.length} transcript(s) found.`, {
        available: true,
        count: transcripts.length,
        meeting_id: meetingId,
        transcripts,
      });
    },
  }),
  defineTool({
    name: 'get_meeting_transcript',
    description:
      'Get metadata for a specific meeting transcript. Returns transcript details without content. ' +
      'Use get_transcript_content to retrieve the actual WebVTT content.',
    schema: z
      .object({
        meeting_id: z.string().min(1),
        transcript_id: z.string().min(1),
      })
      .strict(),
    run: async (params) => {
      await requireLoggedIn();
      const meetingId = params.meeting_id;
      const transcriptId = params.transcript_id;

      const cacheKey = `transcript:${meetingId}:${transcriptId}`;
      const unavailable = await withTranscriptAvailability('Transcript not available.', { meeting_id: meetingId, transcript_id: transcriptId }, () =>
        readThroughGraphCache(cacheKey, GRAPH_CACHE_TTL_MS, () => getMeetingTranscript(meetingId, transcriptId)),
      );
      if (isToolSuccess(unavailable)) return unavailable;

      const transcript = unavailable;

      return ok('Transcript metadata retrieved.', pickTranscript(transcript));
    },
  }),
  defineTool({
    name: 'get_latest_meeting_transcript',
    description:
      'One-step helper for transcript workflows. Given a meeting title/query, Teams join URL, or meeting_id, ' +
      'finds the meeting, selects the newest transcript, and returns WebVTT content. Prefer this over chaining ' +
      'find events -> resolve_meeting -> list transcripts -> get_transcript_content.',
    schema: z
      .object({
        query: z.string().min(1).optional(),
        join_web_url: z.string().url().optional(),
        meeting_id: z.string().min(1).optional(),
        top: z.number().int().positive().max(50).optional(),
        max_chars: z.number().int().positive().max(50000).optional(),
      })
      .strict()
      .refine((p) => p.query || p.join_web_url || p.meeting_id, {
        message: 'query, join_web_url, or meeting_id is required',
      }),
    run: async (params) => {
      await requireLoggedIn();
      const maxChars = params.max_chars;
      const top = params.top ?? 50;
      let meeting: GraphMeeting | null = null;
      let matchedChat: GraphChat | undefined;
      const resolutionErrors: string[] = [];

      if (params.meeting_id) {
        meeting = { id: params.meeting_id } as GraphMeeting;
      } else if (params.join_web_url) {
        meeting = await resolveMeeting(params.join_web_url);
      } else if (params.query) {
        const resolved = await resolveMeetingFromQuery(params.query, top);
        meeting = resolved.meeting;
        matchedChat = resolved.chat;
        resolutionErrors.push(...resolved.errors);
      }

      if (!meeting?.id) {
        return fail('MEETING_NOT_RESOLVABLE', 'Could not resolve a Teams meeting from the provided input.', {
          ...(params.query ? { query: params.query } : {}),
          ...(params.join_web_url ? { join_web_url: params.join_web_url } : {}),
          ...(matchedChat ? { matched_chat: pickChat(matchedChat, false) } : {}),
          ...(resolutionErrors.length > 0 ? { resolution_errors: resolutionErrors.slice(0, 3) } : {}),
        });
      }

      const meetingId = meeting.id;
      const transcript = await transcriptContentForMeeting(meetingId, maxChars);
      return ok('Latest transcript content retrieved.', {
        ...transcript,
        meeting: {
          id: meetingId,
          subject: meeting.subject,
          start_at: meeting.startDateTime,
          end_at: meeting.endDateTime,
          join_web_url: meeting.joinWebUrl,
        },
        ...(matchedChat ? { matched_chat: pickChat(matchedChat, false) } : {}),
      });
    },
  }),
  defineTool({
    name: 'get_transcript_content',
    description:
      'Get the WebVTT content of a meeting transcript. If transcript_id is omitted, uses the newest ' +
      'transcript for the meeting. Returns plain text with timestamps and ' +
      'speaker tags (<v Speaker>). If the transcript is not available, returns available=false ' +
      'with a reason instead of throwing.',
    schema: z
      .object({
        meeting_id: z.string().min(1),
        transcript_id: z.string().min(1).optional(),
        max_chars: z.number().int().positive().max(50000).optional(),
      })
      .strict(),
    run: async (params) => {
      await requireLoggedIn();
      const meetingId = params.meeting_id;
      let transcriptId = params.transcript_id?.trim() ?? '';
      const maxChars = params.max_chars;
      let selectedTranscript: GraphTranscript | null = null;
      let usedFallbackLatest = false;

      if (!transcriptId) {
        selectedTranscript = await pickLatestTranscriptId(meetingId);
        transcriptId = selectedTranscript?.id ?? '';
        usedFallbackLatest = true;
        if (!transcriptId) {
          return ok('Transcript content not available.', {
            available: false,
            reason: 'no_transcripts',
            meeting_id: meetingId,
          });
        }
      }

      let vttContent: string;
      try {
        vttContent = await getTranscriptContent(meetingId, transcriptId);
      } catch (err) {
        const reason = transcriptUnavailableReason(err);
        if (reason) {
          return ok('Transcript content not available.', {
            available: false,
            reason,
            meeting_id: meetingId,
            transcript_id: transcriptId,
          });
        }
        if (!/Invalid transcript id/i.test(err instanceof Error ? err.message : String(err))) {
          throw err;
        }
        selectedTranscript = await pickLatestTranscriptId(meetingId);
        const fallbackId = selectedTranscript?.id ?? '';
        if (!fallbackId || fallbackId === transcriptId) throw err;
        vttContent = await getTranscriptContent(meetingId, fallbackId);
        transcriptId = fallbackId;
        usedFallbackLatest = true;
      }

      // Transcripts are primary content; bypass the global hardMaxChars cap.
      // The schema already limits max_chars to 50 000; default to full content.
      const limit = maxChars ?? vttContent.length;
      const safeLimit = Math.max(200, Math.min(limit, 50_000));
      const normalized = vttContent.replace(/\r\n/g, '\n').trim();
      const content = normalized.slice(0, safeLimit);
      return ok('Transcript content retrieved.', {
        available: true,
        meeting_id: meetingId,
        transcript_id: transcriptId,
        transcript: selectedTranscript ? pickTranscript(selectedTranscript) : undefined,
        used_fallback_latest: usedFallbackLatest,
        format: 'text/vtt',
        content,
        truncated: normalized.length > content.length,
        content_length: normalized.length,
      });
    },
  }),
];
