import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";
import * as msal from "@azure/msal-node";
import fetch from "node-fetch";
import dotenv from "dotenv";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, '.env') });

// Debug helper
function logDebug(msg) {
  try {
    fs.appendFileSync(path.join(__dirname, "server_debug.log"), new Date().toISOString() + " " + msg + "\n");
  } catch (e) { }
}

logDebug("Server starting in " + __dirname);

process.on("uncaughtException", (err) => {
  logDebug("Uncaught Exception: " + err.stack);
  process.exit(1);
});

process.on("unhandledRejection", (reason, promise) => {
  logDebug("Unhandled Rejection: " + reason);
  process.exit(1);
});

// Configuration
const REQUIRED_ENV_VARS = ["AZURE_CLIENT_ID", "AZURE_TENANT_ID"];
const MISSING_ENV_VARS = REQUIRED_ENV_VARS.filter(
  (key) => !process.env[key]
);

if (MISSING_ENV_VARS.length > 0) {
  const msg = `Error: Missing required environment variables: ${MISSING_ENV_VARS.join(", ")}`;
  console.error(msg);
  logDebug(msg);
  process.exit(1);
}

const CLIENT_ID = process.env.AZURE_CLIENT_ID;
const TENANT_ID = process.env.AZURE_TENANT_ID;
const GRAPH_ENDPOINT = "https://graph.microsoft.com/v1.0";

// MSAL Configuration
const msalConfig = {
  auth: {
    clientId: CLIENT_ID,
    authority: `https://login.microsoftonline.com/${TENANT_ID}`,
  },
  system: {
    loggerOptions: {
      loggerCallback(loglevel, message, containsPii) {
        // console.log(message);
      },
      piiLoggingEnabled: false,
      logLevel: msal.LogLevel.Info,
    },
  },
};

const TOKEN_CACHE_PATH = path.join(
  path.dirname(fileURLToPath(import.meta.url)),
  "token_cache.json"
);

// Token Cache Helper
const beforeCacheAccess = async (cacheContext) => {
  if (fs.existsSync(TOKEN_CACHE_PATH)) {
    cacheContext.tokenCache.deserialize(
      fs.readFileSync(TOKEN_CACHE_PATH, "utf-8")
    );
  }
};

const afterCacheAccess = async (cacheContext) => {
  if (cacheContext.cacheHasChanged) {
    fs.writeFileSync(
      TOKEN_CACHE_PATH,
      cacheContext.tokenCache.serialize()
    );
  }
};

const cachePlugin = {
  beforeCacheAccess,
  afterCacheAccess,
};

const pca = new msal.PublicClientApplication({
  ...msalConfig,
  cache: {
    cachePlugin,
  },
});

// Authentication Helper
async function getAccessToken() {
  const accounts = await pca.getTokenCache().getAllAccounts();

  if (accounts.length > 0) {
    try {
      const result = await pca.acquireTokenSilent({
        account: accounts[0],
        scopes: [
          "User.Read",
          "User.Read",
          "Chat.Read",
          "Chat.ReadWrite",
          "Chat.ReadWrite.All",
          "Chat.Create",
          "ChatMember.Read",
          "ChatMember.ReadWrite",
          "ChatMessage.Read",
          "ChatMessage.Send",
          "Team.ReadBasic.All",
          "Team.Create",
          "ChannelMessage.Send",
          "ChannelMessage.Read.All",
          "Channel.Create",
          "TeamsActivity.Send"
        ],
      });
      return result.accessToken;
    } catch (error) {
      console.error("Silent token acquisition failed. Using Device Code flow.");
    }
  }

  // Device Code Flow
  const deviceCodeRequest = {
    deviceCodeCallback: (response) => {
      console.error(response.message); // Print to stderr to be visible in MCP logs without breaking JSON-RPC
    },
    scopes: [
      "User.Read",
      "Chat.Read",
      "Chat.ReadWrite",
      "Chat.Create",
      "Team.ReadBasic.All",
      "Team.Create",
      "ChannelMessage.Send",
      "ChannelMessage.Read.All",
    ],
  };

  try {
    const response = await pca.acquireTokenByDeviceCode(deviceCodeRequest);
    return response.accessToken;
  } catch (error) {
    console.error("Authentication failed:", error);
    throw error;
  }
}

// Graph API Helper
async function callGraphApi(endpoint, method = "GET", body = null) {
  const accessToken = await getAccessToken();

  const headers = {
    Authorization: `Bearer ${accessToken}`,
    "Content-Type": "application/json",
  };

  const options = {
    method,
    headers,
  };

  if (body) {
    options.body = JSON.stringify(body);
  }

  const response = await fetch(`${GRAPH_ENDPOINT}${endpoint}`, options);

  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(`Graph API error (${response.status}): ${errorText}`);
  }

  // Handle 204 No Content
  if (response.status === 204) {
    return null;
  }

  // Some POST requests (like create chat) return 201 Created
  return response.json();
}

// MCP Server Setup
const server = new Server(
  {
    name: "mcp-teams-01",
    version: "1.0.0",
  },
  {
    capabilities: {
      tools: {},
    },
  }
);

// Define Tools
server.setRequestHandler(ListToolsRequestSchema, async () => {
  return {
    tools: [
      {
        name: "list_chats",
        description: "List recent one-on-one and group chats.",
        inputSchema: {
          type: "object",
          properties: {
            limit: {
              type: "number",
              description: "Number of chats to list (default 10)",
            },
          },
        },
      },
      {
        name: "send_chat_message",
        description: "Send a message to a specific chat.",
        inputSchema: {
          type: "object",
          properties: {
            chatId: {
              type: "string",
              description: "The ID of the chat",
            },
            message: {
              type: "string",
              description: "The message content",
            },
          },
          required: ["chatId", "message"],
        },
      },
      {
        name: "create_chat",
        description: "Create a new one-on-one or group chat.",
        inputSchema: {
          type: "object",
          properties: {
            chatType: {
              type: "string",
              description: "Type of chat: 'oneOnOne' or 'group'",
              enum: ["oneOnOne", "group"],
            },
            members: {
              type: "array",
              description: "List of user emails (UPNs) to include in the chat. For oneOnOne, provide one other email. For group, provide multiple.",
              items: {
                type: "string"
              }
            },
            topic: {
              type: "string",
              description: "Topic (title) for group chats. Ignored for oneOnOne.",
            }
          },
          required: ["chatType", "members"],
        },
      },
      {
        name: "list_chat_messages",
        description: "List messages in a specific chat.",
        inputSchema: {
          type: "object",
          properties: {
            chatId: {
              type: "string",
              description: "The ID of the chat",
            },
            limit: {
              type: "number",
              description: "Number of messages to list (default 20)",
            },
          },
          required: ["chatId"],
        },
      },
      {
        name: "list_teams",
        description: "List the teams the user has joined.",
        inputSchema: {
          type: "object",
          properties: {
            limit: {
              type: "number",
              description: "Number of teams to list (default 10)",
            },
          },
        },
      },
      {
        name: "list_channels",
        description: "List channels in a specific team.",
        inputSchema: {
          type: "object",
          properties: {
            teamId: {
              type: "string",
              description: "The ID of the team",
            },
          },
          required: ["teamId"],
        },
      },
      {
        name: "send_channel_message",
        description: "Send a message to a specific channel in a team.",
        inputSchema: {
          type: "object",
          properties: {
            teamId: {
              type: "string",
              description: "The ID of the team",
            },
            channelId: {
              type: "string",
              description: "The ID of the channel",
            },
            message: {
              type: "string",
              description: "The message content",
            },
          },
          required: ["teamId", "channelId", "message"],
        },
      },
      {
        name: "create_team",
        description: "Create a new team.",
        inputSchema: {
          type: "object",
          properties: {
            displayName: {
              type: "string",
              description: "Display name of the team"
            },
            description: {
              type: "string",
              description: "Description of the team"
            }
          },
          required: ["displayName"]
        }
      }
    ],
  };
});

// Handle Tool Requests
server.setRequestHandler(CallToolRequestSchema, async (request) => {
  try {
    switch (request.params.name) {
      case "list_chats": {
        const limit = request.params.arguments?.limit || 10;
        const result = await callGraphApi(`/me/chats?$expand=lastMessagePreview&$top=${limit}`);

        const chats = result.value.map(chat => ({
          id: chat.id,
          topic: chat.topic || (chat.chatType === "oneOnOne" ? "One-on-One" : "Group Chat"),
          type: chat.chatType,
          lastMessage: chat.lastMessagePreview?.body?.content || "No messages",
          lastUpdated: chat.lastUpdatedDateTime,
          webUrl: chat.webUrl
        }));

        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(chats, null, 2),
            },
          ],
        };
      }

      case "send_chat_message": {
        const { chatId, message } = request.params.arguments;
        const body = {
          body: {
            content: message,
          },
        };
        await callGraphApi(`/chats/${chatId}/messages`, "POST", body);
        return {
          content: [
            {
              type: "text",
              text: `Message sent to chat ${chatId}`,
            },
          ],
        };
      }

      case "list_chat_messages": {
        const { chatId } = request.params.arguments;
        const limit = request.params.arguments?.limit || 20;

        const result = await callGraphApi(`/chats/${chatId}/messages?$top=${limit}`);

        const messages = result.value.map(msg => ({
          id: msg.id,
          createdDateTime: msg.createdDateTime,
          from: msg.from?.user?.displayName || "Unknown",
          content: msg.body?.content || "(No content)",
          type: msg.messageType
        }));

        return {
          content: [{
            type: "text",
            text: JSON.stringify(messages, null, 2)
          }]
        };
      }

      case "create_chat": {
        const { chatType, members, topic } = request.params.arguments;

        // Resolve emails to IDs (Graph API requires user IDs for chat creation mostly, but we can try UPNs with specific binding)
        // Ideally we need to lookup users first. For simplicity let's try assuming UPNs work or we need a helper.
        // The doc says: "https://graph.microsoft.com/v1.0/chats"
        // members: [{ "@odata.type": "#microsoft.graph.aadUserConversationMember", roles: ["owner"], "user@odata.bind": "https://graph.microsoft.com/v1.0/users('user-id')" }]
        // We actually need user IDs. Let's make a quick lookup helper for UPN -> ID if possible.
        // OR we just ask the user for IDs? No, that's bad UX.
        // Let's implement a quick lookup.

        const memberBindings = await Promise.all(members.map(async (email) => {
          // Quick lookup for user ID
          try {
            const userRes = await callGraphApi(`/users/${email}?$select=id`);
            return {
              "@odata.type": "#microsoft.graph.aadUserConversationMember",
              roles: ["owner"],
              "user@odata.bind": `https://graph.microsoft.com/v1.0/users('${userRes.id}')`
            };
          } catch (e) {
            throw new Error(`Could not find user ${email}: ${e.message}`);
          }
        }));

        // Add self as member if not included? Typically "Create chat" implies 'me' + others. 
        // Graph API requires 'me' to be in the list for a 1:1 chat or group chat usually.
        // Let's get 'me' ID first.
        const me = await callGraphApi("/me?$select=id");
        const myBind = {
          "@odata.type": "#microsoft.graph.aadUserConversationMember",
          roles: ["owner"],
          "user@odata.bind": `https://graph.microsoft.com/v1.0/users('${me.id}')`
        };

        // Avoid duplicate me if user added themselves
        if (!members.includes(me.userPrincipalName) && !members.includes(me.mail)) {
          memberBindings.push(myBind);
        }

        const body = {
          chatType: chatType,
          members: memberBindings
        };

        if (chatType === "group" && topic) {
          body.topic = topic;
        }

        const result = await callGraphApi("/chats", "POST", body);

        return {
          content: [{
            type: "text",
            text: `Chat created: ${result.id} (Web URL: ${result.webUrl})`
          }]
        };
      }

      case "list_teams": {
        // me/joinedTeams does not support $top on v1.0
        const result = await callGraphApi(`/me/joinedTeams`);

        const teams = result.value.map(team => ({
          id: team.id,
          displayName: team.displayName,
          description: team.description,
          webUrl: team.webUrl
        }));

        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(teams, null, 2),
            },
          ],
        };
      }

      case "list_channels": {
        const { teamId } = request.params.arguments;
        const result = await callGraphApi(`/teams/${teamId}/channels`);

        const channels = result.value.map(channel => ({
          id: channel.id,
          displayName: channel.displayName,
          description: channel.description,
          webUrl: channel.webUrl
        }));

        return {
          content: [{
            type: "text",
            text: JSON.stringify(channels, null, 2)
          }]
        };
      }

      case "send_channel_message": {
        const { teamId, channelId, message } = request.params.arguments;
        const body = {
          body: {
            content: message
          }
        };
        await callGraphApi(`/teams/${teamId}/channels/${channelId}/messages`, "POST", body);

        return {
          content: [{
            type: "text",
            text: `Message sent to channel ${channelId} in team ${teamId}`
          }]
        };
      }

      case "create_team": {
        const { displayName, description } = request.params.arguments;
        const body = {
          "template@odata.bind": "https://graph.microsoft.com/v1.0/teamsTemplates('standard')",
          displayName,
          description
        };

        // Creating a team is async and returns a 202 Accepted with a Location header.
        // However, node-fetch simple usage might just return 202.
        // For MCP simplicity, we'll try to just return "Creation initiated".
        // Note: create team requires "Team.Create" permission.

        try {
          await callGraphApi("/teams", "POST", body);
          return {
            content: [{
              type: "text",
              text: `Team creation initiated for "${displayName}". This process is asynchronous and may take a moment.`
            }]
          };
        } catch (e) {
          // Sometimes it fails if the user doesn't have permission to create M365 groups.
          throw e;
        }
      }

      default:
        throw new Error(`Unknown tool: ${request.params.name}`);
    }
  } catch (error) {
    return {
      content: [
        {
          type: "text",
          text: `Error: ${error.message}`,
        },
      ],
      isError: true,
    };
  }
});

// Start Server
logDebug("Initializing server transport...");
const transport = new StdioServerTransport();
await server.connect(transport);
logDebug("Server connected and running.");
