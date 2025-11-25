import express from 'express';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js';
import { ListToolsRequestSchema, CallToolRequestSchema, ErrorCode, McpError } from '@modelcontextprotocol/sdk/types.js';
import axios from 'axios';

// ============================================================================
// CONFIGURATION
// ============================================================================

const GRAPH_API_BASE_URL = 'https://graph.microsoft.com/v1.0';

// Store to hold access tokens per session/request
const sessionTokens = new Map<string, string>();

// ============================================================================
// MICROSOFT GRAPH API HELPER FUNCTION
// ============================================================================

/**
 * Helper function to make API calls to Microsoft Graph
 * @param accessToken - The user's access token from the authorization header
 */
async function callGraphAPI(accessToken: string, endpoint: string, method: 'GET' | 'POST' | 'PATCH' | 'DELETE' = 'GET', data?: any, params?: Record<string, any>) {
  try {
    const response = await axios({
      method,
      url: `${GRAPH_API_BASE_URL}${endpoint}`,
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      data: method !== 'GET' ? data : undefined,
      params: method === 'GET' ? params : undefined
    });
    return response.data;
  } catch (error: any) {
    const errorMessage = error.response?.data?.error?.message || error.message;
    throw new McpError(
      ErrorCode.InternalError,
      `Microsoft Graph API Error: ${errorMessage}`
    );
  }
}

/**
 * Extract access token from request headers
 */
function extractAccessToken(req: any): string {
  const authHeader = req.headers.authorization || req.headers.Authorization;
  if (!authHeader) {
    throw new McpError(
      ErrorCode.InvalidRequest,
      'Missing Authorization header. Please authenticate with your Microsoft account.'
    );
  }
  
  // Handle "Bearer <token>" format
  if (authHeader.startsWith('Bearer ')) {
    return authHeader.substring(7);
  }
  
  return authHeader;
}

// ============================================================================
// MCP TOOLS DEFINITION
// ============================================================================

const tools = [
  {
    name: 'list_messages',
    description: 'Retrieve a list of messages from the user\'s mailbox. Returns the most recent messages with details like subject, sender, preview, and received date. Supports optional filtering by folder and limiting the number of results.',
    inputSchema: {
      type: 'object',
      properties: {
        folder: {
          type: 'string',
          description: 'Mail folder to list messages from. Common values: Inbox, SentItems, Drafts, DeletedItems, or a folder ID',
          default: 'Inbox'
        },
        top: {
          type: 'number',
          description: 'Maximum number of messages to return (1-999)',
          default: 25
        },
        skip: {
          type: 'number',
          description: 'Number of messages to skip for pagination',
          default: 0
        }
      }
    }
  },
  {
    name: 'get_message',
    description: 'Retrieve detailed information about a specific email message by its ID. Returns complete message content including subject, body, sender, recipients, attachments, and metadata.',
    inputSchema: {
      type: 'object',
      properties: {
        message_id: {
          type: 'string',
          description: 'The unique ID of the message to retrieve'
        }
      },
      required: ['message_id']
    }
  },
  {
    name: 'send_mail',
    description: 'Send a new email message from the user\'s mailbox. Allows setting subject, body content (text or HTML), recipients (to, cc, bcc), and importance level. The message is sent immediately.',
    inputSchema: {
      type: 'object',
      properties: {
        subject: {
          type: 'string',
          description: 'Email subject line'
        },
        body_content: {
          type: 'string',
          description: 'Email body content'
        },
        body_type: {
          type: 'string',
          description: 'Body content type: Text or HTML',
          default: 'Text'
        },
        to_recipients: {
          type: 'array',
          items: {
            type: 'string'
          },
          description: 'Array of recipient email addresses'
        },
        cc_recipients: {
          type: 'array',
          items: {
            type: 'string'
          },
          description: 'Array of CC recipient email addresses (optional)'
        },
        importance: {
          type: 'string',
          description: 'Message importance: Low, Normal, or High',
          default: 'Normal'
        }
      },
      required: ['subject', 'body_content', 'to_recipients']
    }
  },
  {
    name: 'search_messages',
    description: 'Search for messages in the user\'s mailbox using keywords. Searches across message subject, body, sender, and recipients. Returns matching messages with relevance scoring.',
    inputSchema: {
      type: 'object',
      properties: {
        search_query: {
          type: 'string',
          description: 'Search keywords or phrase to find in messages'
        },
        top: {
          type: 'number',
          description: 'Maximum number of results to return',
          default: 25
        }
      },
      required: ['search_query']
    }
  },
  {
    name: 'list_folders',
    description: 'List all mail folders in the user\'s mailbox. Returns folder names, IDs, total item count, and unread item count. Useful for discovering available folders before filtering messages.',
    inputSchema: {
      type: 'object',
      properties: {}
    }
  },
  {
    name: 'create_draft',
    description: 'Create a new draft email message without sending it. The draft is saved to the Drafts folder and can be edited or sent later. Allows setting subject, body, and recipients.',
    inputSchema: {
      type: 'object',
      properties: {
        subject: {
          type: 'string',
          description: 'Email subject line'
        },
        body_content: {
          type: 'string',
          description: 'Email body content'
        },
        body_type: {
          type: 'string',
          description: 'Body content type: Text or HTML',
          default: 'Text'
        },
        to_recipients: {
          type: 'array',
          items: {
            type: 'string'
          },
          description: 'Array of recipient email addresses (optional)'
        }
      },
      required: ['subject', 'body_content']
    }
  },
  {
    name: 'delete_message',
    description: 'Permanently delete a message from the mailbox or move it to Deleted Items folder. Use with caution as this action may be irreversible depending on mailbox settings.',
    inputSchema: {
      type: 'object',
      properties: {
        message_id: {
          type: 'string',
          description: 'The unique ID of the message to delete'
        }
      },
      required: ['message_id']
    }
  },
  {
    name: 'reply_to_message',
    description: 'Reply to an existing email message. Automatically addresses the reply to the original sender and includes the original message context. Optionally reply to all recipients.',
    inputSchema: {
      type: 'object',
      properties: {
        message_id: {
          type: 'string',
          description: 'The unique ID of the message to reply to'
        },
        comment: {
          type: 'string',
          description: 'Reply message content'
        },
        reply_all: {
          type: 'boolean',
          description: 'If true, replies to all recipients; if false, replies only to sender',
          default: false
        }
      },
      required: ['message_id', 'comment']
    }
  },
  {
    name: 'move_message',
    description: 'Move a message to a different folder in the mailbox. Specify the destination folder by its well-known name (e.g., Inbox, Drafts, DeletedItems) or folder ID.',
    inputSchema: {
      type: 'object',
      properties: {
        message_id: {
          type: 'string',
          description: 'The unique ID of the message to move'
        },
        destination_folder: {
          type: 'string',
          description: 'Destination folder name or ID (e.g., Inbox, Drafts, DeletedItems, or a folder ID)'
        }
      },
      required: ['message_id', 'destination_folder']
    }
  },
  {
    name: 'mark_as_read',
    description: 'Mark a message as read or unread. Updates the message\'s read status in the mailbox.',
    inputSchema: {
      type: 'object',
      properties: {
        message_id: {
          type: 'string',
          description: 'The unique ID of the message'
        },
        is_read: {
          type: 'boolean',
          description: 'True to mark as read, false to mark as unread',
          default: true
        }
      },
      required: ['message_id']
    }
  }
];

// ============================================================================
// MCP SERVER SETUP - Create server factory function
// ============================================================================

/**
 * Create a new MCP server instance with token from session
 */
function createMCPServer(accessToken: string) {
  const server = new Server(
    {
      name: 'outlook-mcp-server',
      version: '1.0.0'
    },
    {
      capabilities: {
        tools: {}
      }
    }
  );

  // Handle list tools request
  server.setRequestHandler(ListToolsRequestSchema, async () => {
    return { tools };
  });

  // Handle tool execution
  server.setRequestHandler(CallToolRequestSchema, async (request) => {
    const { name, arguments: args } = request.params;

    try {
      switch (name) {
        case 'list_messages': {
          const { folder = 'Inbox', top = 25, skip = 0 } = args as { 
            folder?: string;
            top?: number;
            skip?: number;
          };
          
          const params: Record<string, any> = {
            $top: top,
            $skip: skip,
            $select: 'id,subject,from,receivedDateTime,bodyPreview,isRead,hasAttachments',
            $orderby: 'receivedDateTime desc'
          };
          
          const result = await callGraphAPI(accessToken, `/me/mailFolders/${folder}/messages`, 'GET', undefined, params);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(result, null, 2)
              }
            ]
          };
        }

        case 'get_message': {
          const { message_id } = args as { message_id: string };
          
          const result = await callGraphAPI(accessToken, `/me/messages/${message_id}`);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(result, null, 2)
              }
            ]
          };
        }

        case 'send_mail': {
          const { 
            subject, 
            body_content, 
            body_type = 'Text', 
            to_recipients,
            cc_recipients,
            importance = 'Normal'
          } = args as { 
            subject: string;
            body_content: string;
            body_type?: string;
            to_recipients: string[];
            cc_recipients?: string[];
            importance?: string;
          };
          
          const message = {
            message: {
              subject: subject,
              body: {
                contentType: body_type,
                content: body_content
              },
              toRecipients: to_recipients.map(email => ({
                emailAddress: { address: email }
              })),
              ...(cc_recipients && {
                ccRecipients: cc_recipients.map(email => ({
                  emailAddress: { address: email }
                }))
              }),
              importance: importance
            }
          };
          
          await callGraphAPI(accessToken, '/me/sendMail', 'POST', message);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify({ status: 'success', message: 'Email sent successfully' }, null, 2)
              }
            ]
          };
        }

        case 'search_messages': {
          const { search_query, top = 25 } = args as { 
            search_query: string;
            top?: number;
          };
          
          const params = {
            $search: `"${search_query}"`,
            $top: top,
            $select: 'id,subject,from,receivedDateTime,bodyPreview,isRead'
          };
          
          const result = await callGraphAPI(accessToken, '/me/messages', 'GET', undefined, params);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(result, null, 2)
              }
            ]
          };
        }

        case 'list_folders': {
          const params = {
            $select: 'id,displayName,totalItemCount,unreadItemCount'
          };
          
          const result = await callGraphAPI(accessToken, '/me/mailFolders', 'GET', undefined, params);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(result, null, 2)
              }
            ]
          };
        }

        case 'create_draft': {
          const { 
            subject, 
            body_content, 
            body_type = 'Text', 
            to_recipients
          } = args as { 
            subject: string;
            body_content: string;
            body_type?: string;
            to_recipients?: string[];
          };
          
          const message = {
            subject: subject,
            body: {
              contentType: body_type,
              content: body_content
            },
            ...(to_recipients && {
              toRecipients: to_recipients.map(email => ({
                emailAddress: { address: email }
              }))
            })
          };
          
          const result = await callGraphAPI(accessToken, '/me/messages', 'POST', message);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(result, null, 2)
              }
            ]
          };
        }

        case 'delete_message': {
          const { message_id } = args as { message_id: string };
          
          await callGraphAPI(accessToken, `/me/messages/${message_id}`, 'DELETE');
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify({ status: 'success', message: 'Message deleted successfully' }, null, 2)
              }
            ]
          };
        }

        case 'reply_to_message': {
          const { message_id, comment, reply_all = false } = args as { 
            message_id: string;
            comment: string;
            reply_all?: boolean;
          };
          
          const endpoint = reply_all ? 'replyAll' : 'reply';
          const replyData = { comment: comment };
          
          await callGraphAPI(accessToken, `/me/messages/${message_id}/${endpoint}`, 'POST', replyData);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify({ status: 'success', message: 'Reply sent successfully' }, null, 2)
              }
            ]
          };
        }

        case 'move_message': {
          const { message_id, destination_folder } = args as { 
            message_id: string;
            destination_folder: string;
          };
          
          const moveData = { destinationId: destination_folder };
          const result = await callGraphAPI(accessToken, `/me/messages/${message_id}/move`, 'POST', moveData);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(result, null, 2)
              }
            ]
          };
        }

        case 'mark_as_read': {
          const { message_id, is_read = true } = args as { 
            message_id: string;
            is_read?: boolean;
          };
          
          const updateData = { isRead: is_read };
          const result = await callGraphAPI(accessToken, `/me/messages/${message_id}`, 'PATCH', updateData);
          
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(result, null, 2)
              }
            ]
          };
        }

        default:
          throw new McpError(
            ErrorCode.MethodNotFound,
            `Unknown tool: ${name}`
          );
      }
    } catch (error: any) {
      if (error instanceof McpError) {
        throw error;
      }
      throw new McpError(
        ErrorCode.InternalError,
        `Error executing tool ${name}: ${error.message}`
      );
    }
  });

  return server;
}

// ============================================================================
// EXPRESS SERVER SETUP
// ============================================================================

const app = express();
const PORT = process.env.PORT || 3000;

// Health check endpoint
app.get('/', (req, res) => {
  res.json({
    name: 'Outlook MCP Server',
    version: '1.0.0',
    status: 'running',
    description: 'MCP server for Microsoft Outlook using Graph API',
    tools: tools.length
  });
});

// MCP endpoint using streamable HTTP transport
app.post('/mcp', async (req, res) => {
  try {
    // Extract access token from HTTP headers
    const accessToken = extractAccessToken(req);
    
    // Create a new server instance for this request
    const server = createMCPServer(accessToken);
    
    const transport = new StreamableHTTPServerTransport({
      sessionIdGenerator: undefined,
    });

    res.on('close', () => {
      transport.close();
    });

    await server.connect(transport);
    await transport.handleRequest(req, res, req.body);
  } catch (error: any) {
    console.error('Error handling MCP request:', error);
    if (!res.headersSent) {
      res.status(500).json({
        jsonrpc: '2.0',
        error: {
          code: -32603,
          message: 'Internal server error',
        },
        id: null,
      });
    }
  }
});

// Start the server
app.listen(PORT, () => {
  console.log(`Outlook MCP Server is running on port ${PORT}`);
  console.log(`MCP endpoint: http://localhost:${PORT}/mcp`);
  console.log(`Health check: http://localhost:${PORT}/`);
});
