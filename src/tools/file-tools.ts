/**
 * File-related tool handlers.
 */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolContext, ToolImage, ToolResult } from './index.js';
import { handleApiResult } from './index.js';
import { getSharedFiles } from '../api/files-api.js';
import { fetchTeamsImage } from '../api/image-api.js';
import { getMessage } from '../api/chatsvc-messaging.js';
import { ErrorCode, createError } from '../types/errors.js';
import {
  DEFAULT_FILES_PAGE_SIZE,
  MAX_FILES_PAGE_SIZE,
} from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Schemas
// ─────────────────────────────────────────────────────────────────────────────

export const GetSharedFilesInputSchema = z.object({
  conversationId: z.string().min(1),
  pageSize: z.number().min(1).max(MAX_FILES_PAGE_SIZE).optional().default(DEFAULT_FILES_PAGE_SIZE),
  skipToken: z.string().optional(),
});

export const GetImageInputSchema = z.object({
  url: z.string().url().optional(),
  conversationId: z.string().min(1).optional(),
  messageId: z.string().min(1).optional(),
  imageIndex: z.number().int().min(0).optional(),
});

// ─────────────────────────────────────────────────────────────────────────────
// Tool Definitions
// ─────────────────────────────────────────────────────────────────────────────

const getSharedFilesToolDefinition: Tool = {
  name: 'teams_get_shared_files',
  description: 'Get files and links shared in a Teams conversation. Returns file names, URLs, extensions, sizes, and who shared them. Works for channels, group chats, 1:1 chats, and meeting chats. Use the conversationId from other tools (teams_get_favorites, teams_search, teams_find_channel, teams_get_chat). Supports pagination via skipToken for conversations with many files.',
  inputSchema: {
    type: 'object',
    properties: {
      conversationId: {
        type: 'string',
        description: 'The conversation ID to get shared files for (e.g., "19:abc@thread.tacv2" for a channel, or a chat conversation ID).',
      },
      pageSize: {
        type: 'number',
        description: `Number of items per page (default: ${DEFAULT_FILES_PAGE_SIZE}, max: ${MAX_FILES_PAGE_SIZE})`,
      },
      skipToken: {
        type: 'string',
        description: 'Continuation token from a previous response to get the next page of results.',
      },
    },
    required: ['conversationId'],
  },
};

const getImageToolDefinition: Tool = {
  name: 'teams_get_image',
  description: 'Download and view an inline image from a Teams message using the existing authenticated Teams session (no extra login or Graph API permissions required). Pass either a direct image `url` from a message\'s `images` array (returned by teams_get_thread / teams_get_message), OR pass `conversationId` + `messageId` to fetch the inline image(s) attached to that message directly. Returns the image as an MCP image content block alongside metadata.',
  inputSchema: {
    type: 'object',
    properties: {
      url: {
        type: 'string',
        description: 'Direct HTTPS image URL from a message\'s `images[].url` field (e.g., https://us-api.asm.skype.com/v1/objects/.../views/imgo).',
      },
      conversationId: {
        type: 'string',
        description: 'Conversation ID containing the message (use together with messageId as an alternative to url).',
      },
      messageId: {
        type: 'string',
        description: 'Message ID to fetch inline images from (use together with conversationId as an alternative to url).',
      },
      imageIndex: {
        type: 'number',
        description: 'Optional 0-based index of a specific image when fetching via conversationId + messageId. If omitted, fetches up to 5 inline images from the message.',
      },
    },
  },
};

// ─────────────────────────────────────────────────────────────────────────────
// Handlers
// ─────────────────────────────────────────────────────────────────────────────

async function handleGetSharedFiles(
  input: z.infer<typeof GetSharedFilesInputSchema>,
  _ctx: ToolContext
): Promise<ToolResult> {
  const result = await getSharedFiles(input.conversationId, {
    pageSize: input.pageSize,
    skipToken: input.skipToken,
  });

  return handleApiResult(result, (value) => ({
    conversationId: value.conversationId,
    returned: value.returned,
    files: value.files,
    ...(value.skipToken ? { skipToken: value.skipToken, hasMore: true } : { hasMore: false }),
  }));
}

const MAX_IMAGES_PER_MESSAGE = 5;

async function handleGetImage(
  input: z.infer<typeof GetImageInputSchema>,
  _ctx: ToolContext
): Promise<ToolResult> {
  if (!input.url && !(input.conversationId && input.messageId)) {
    return {
      success: false,
      error: createError(
        ErrorCode.INVALID_INPUT,
        'Provide either `url` OR both `conversationId` and `messageId`.'
      ),
    };
  }

  if (input.url) {
    const fetched = await fetchTeamsImage(input.url);
    if (!fetched.ok) {
      return { success: false, error: fetched.error };
    }
    const img = fetched.value;
    return {
      success: true,
      data: {
        count: 1,
        images: [{ url: img.url, mimeType: img.mimeType, sizeBytes: img.sizeBytes }],
      },
      images: [{ data: img.base64, mimeType: img.mimeType }],
    };
  }

  const msgResult = await getMessage(input.conversationId!, input.messageId!);
  if (!msgResult.ok) {
    return { success: false, error: msgResult.error };
  }

  const msgImages = msgResult.value.images ?? [];
  if (msgImages.length === 0) {
    return {
      success: false,
      error: createError(
        ErrorCode.INVALID_INPUT,
        `Message ${input.messageId} in ${input.conversationId} does not contain any inline images.`
      ),
    };
  }

  let selected = msgImages.slice(0, MAX_IMAGES_PER_MESSAGE);
  if (input.imageIndex !== undefined) {
    if (input.imageIndex >= msgImages.length) {
      return {
        success: false,
        error: createError(
          ErrorCode.INVALID_INPUT,
          `imageIndex ${input.imageIndex} out of range (message has ${msgImages.length} inline image(s)).`
        ),
      };
    }
    selected = [msgImages[input.imageIndex]];
  }

  const metadata: Array<{ url: string; alt?: string; mimeType: string; sizeBytes: number }> = [];
  const imageBlocks: ToolImage[] = [];

  for (const item of selected) {
    const fetched = await fetchTeamsImage(item.url);
    if (!fetched.ok) {
      return { success: false, error: fetched.error };
    }
    metadata.push({
      url: fetched.value.url,
      ...(item.alt ? { alt: item.alt } : {}),
      mimeType: fetched.value.mimeType,
      sizeBytes: fetched.value.sizeBytes,
    });
    imageBlocks.push({
      data: fetched.value.base64,
      mimeType: fetched.value.mimeType,
    });
  }

  return {
    success: true,
    data: {
      conversationId: input.conversationId,
      messageId: input.messageId,
      count: imageBlocks.length,
      totalInMessage: msgImages.length,
      images: metadata,
    },
    images: imageBlocks,
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

export const getSharedFilesTool: RegisteredTool<typeof GetSharedFilesInputSchema> = {
  definition: getSharedFilesToolDefinition,
  schema: GetSharedFilesInputSchema,
  handler: handleGetSharedFiles,
};

export const getImageTool: RegisteredTool<typeof GetImageInputSchema> = {
  definition: getImageToolDefinition,
  schema: GetImageInputSchema,
  handler: handleGetImage,
};

/** All file-related tools. */
export const fileTools = [getSharedFilesTool, getImageTool];
