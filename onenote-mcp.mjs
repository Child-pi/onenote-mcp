#!/usr/bin/env node

import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { DeviceCodeCredential } from '@azure/identity';
import dotenv from 'dotenv';
import fetch from 'node-fetch';
import {
  getStoredAccessToken,
  saveAccessToken,
  createGraphClient
} from './utils.js';

// Load environment variables
dotenv.config();

// Create the MCP server
const server = new McpServer(
  { 
    name: "onenote",
    version: "1.1.0",
    description: "OneNote MCP Server with enhanced security and validation"
  }
);

// Client ID for Microsoft Graph API access
const clientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'; // Microsoft Graph Explorer client ID
const scopes = ['Notes.Read.All', 'Notes.ReadWrite.All', 'User.Read'];

/**
 * Ensures we have a valid Graph client by checking stored token or environment variables.
 */
async function getAuthenticatedClient() {
  let token = getStoredAccessToken() || process.env.GRAPH_ACCESS_TOKEN;
  if (!token) {
    throw new Error("Not authenticated. Please use the 'authenticate' tool or set GRAPH_ACCESS_TOKEN.");
  }
  return createGraphClient(token);
}

// Tool for starting authentication flow
server.tool(
  "authenticate",
  "Start the Microsoft Graph authentication flow via device code",
  {},
  async () => {
    const credential = new DeviceCodeCredential({
      clientId: clientId,
      userPromptCallback: (info) => {
        // This must be shown to the user
        console.error('\n' + info.message);
      }
    });

    try {
      const tokenResponse = await credential.getToken(scopes);
      saveAccessToken(tokenResponse.token);
      
      return {
        content: [{ type: "text", text: "Authentication successful and token saved." }]
      };
    } catch (error) {
      return {
        isError: true,
        content: [{ type: "text", text: `Authentication failed: ${error.message}` }]
      };
    }
  }
);

// Tool for saving an access token manually
server.tool(
  "saveAccessToken",
  "Save a Microsoft Graph access token manually",
  {
    accessToken: { type: "string", description: "The Microsoft Graph access token" }
  },
  async ({ accessToken }) => {
    // Basic JWT-like length check for Graph tokens
    if (!accessToken || accessToken.length < 100) {
      return { isError: true, content: [{ type: "text", text: "Invalid or too short access token provided." }] };
    }
    saveAccessToken(accessToken);
    return {
      content: [{ type: "text", text: "Access token saved successfully" }]
    };
  }
);

// Tool for listing all notebooks
server.tool(
  "listNotebooks",
  "List all OneNote notebooks",
  {},
  async () => {
    try {
      const client = await getAuthenticatedClient();
      const response = await client.api("/me/onenote/notebooks").get();
      return { content: [{ type: "text", text: JSON.stringify(response.value, null, 2) }] };
    } catch (error) {
      return { isError: true, content: [{ type: "text", text: `Error: ${error.message}` }] };
    }
  }
);

// Tool for listing sections in a notebook
server.tool(
  "listSections",
  "List all sections in a specific notebook",
  {
    notebookId: { type: "string", description: "The ID of the notebook to list sections from", optional: true }
  },
  async ({ notebookId }) => {
    try {
      const client = await getAuthenticatedClient();
      const endpoint = notebookId
        ? `/me/onenote/notebooks/${encodeURIComponent(notebookId)}/sections`
        : "/me/onenote/sections";
      const response = await client.api(endpoint).get();
      return { content: [{ type: "text", text: JSON.stringify(response.value, null, 2) }] };
    } catch (error) {
      return { isError: true, content: [{ type: "text", text: `Error: ${error.message}` }] };
    }
  }
);

// Tool for listing pages in a section
server.tool(
  "listPages",
  "List all pages in a specific section",
  {
    sectionId: { type: "string", description: "The ID of the section to list pages from", optional: true }
  },
  async ({ sectionId }) => {
    try {
      const client = await getAuthenticatedClient();
      const endpoint = sectionId
        ? `/me/onenote/sections/${encodeURIComponent(sectionId)}/pages`
        : "/me/onenote/pages";
      const response = await client.api(endpoint).get();
      return { content: [{ type: "text", text: JSON.stringify(response.value, null, 2) }] };
    } catch (error) {
      return { isError: true, content: [{ type: "text", text: `Error: ${error.message}` }] };
    }
  }
);

// Tool for getting the content of a page
server.tool(
  "getPage",
  "Get the HTML content of a specific page by ID",
  {
    pageId: { type: "string", description: "The unique ID of the OneNote page" }
  },
  async ({ pageId }) => {
    try {
      const client = await getAuthenticatedClient();
      const token = getStoredAccessToken() || process.env.GRAPH_ACCESS_TOKEN;
      
      const response = await fetch(`https://graph.microsoft.com/v1.0/me/onenote/pages/${encodeURIComponent(pageId)}/content`, {
        headers: { 'Authorization': `Bearer ${token}` }
      });
      
      if (!response.ok) {
        throw new Error(`Failed to fetch page content: ${response.statusText}`);
      }
      
      const content = await response.text();
      return { content: [{ type: "text", text: content }] };
    } catch (error) {
      return { isError: true, content: [{ type: "text", text: `Error: ${error.message}` }] };
    }
  }
);

// Tool for creating a new page
server.tool(
  "createPage",
  "Create a new page in a specific section",
  {
    sectionId: { type: "string", description: "The ID of the section where the page will be created" },
    title: { type: "string", description: "The title of the new page", optional: true },
    htmlContent: { type: "string", description: "The HTML content of the page", optional: true }
  },
  async ({ sectionId, title, htmlContent }) => {
    try {
      const client = await getAuthenticatedClient();
      const pageHtml = `
        <!DOCTYPE html>
        <html>
          <head>
            <title>${title || 'New Page'}</title>
          </head>
          <body>
            ${htmlContent || '<p>Created via MCP</p>'}
          </body>
        </html>
      `;
      
      const response = await client
        .api(`/me/onenote/sections/${encodeURIComponent(sectionId)}/pages`)
        .header("Content-Type", "application/xhtml+xml")
        .post(pageHtml);
      
      return { content: [{ type: "text", text: JSON.stringify(response, null, 2) }] };
    } catch (error) {
      return { isError: true, content: [{ type: "text", text: `Error: ${error.message}` }] };
    }
  }
);

// Tool for searching pages
server.tool(
  "searchPages",
  "Search for pages containing a specific term",
  {
    query: { type: "string", description: "The search term to look for in page titles" }
  },
  async ({ query }) => {
    try {
      const client = await getAuthenticatedClient();
      const response = await client.api("/me/onenote/pages").get();
      
      const results = query
        ? response.value.filter(p => p.title?.toLowerCase().includes(query.toLowerCase()))
        : response.value;
        
      return { content: [{ type: "text", text: JSON.stringify(results, null, 2) }] };
    } catch (error) {
      return { isError: true, content: [{ type: "text", text: `Error: ${error.message}` }] };
    }
  }
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error('OneNote MCP Server started');
}

main().catch(error => {
  console.error('Fatal error:', error);
  process.exit(1);
});
