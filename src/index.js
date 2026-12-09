#!/usr/bin/env node
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { loadConfig } from './config.js';
import { OutlookCalendarService } from './outlookService.js';

const { cacheTtlMinutes } = loadConfig();
const calendar = new OutlookCalendarService(cacheTtlMinutes);

const server = new McpServer({ name: 'outlook-calendar-mcp', version: '1.0.0' });

/** Parses an optional ISO date string, defaulting to `fallback` when absent. */
function parseDateOrDefault(value, fallback) {
  return value ? new Date(value) : fallback;
}

server.tool(
  'list_events',
  'Lists calendar events (recurring events expanded) between two dates. ' +
    'Defaults to the next 7 days if no range is given.',
  {
    startDate: z.string().optional().describe('ISO date/time, e.g. 2026-12-09. Defaults to now.'),
    endDate: z.string().optional().describe('ISO date/time. Defaults to 7 days after startDate.'),
  },
  async ({ startDate, endDate }) => {
    const start = parseDateOrDefault(startDate, new Date());
    const end = parseDateOrDefault(endDate, new Date(start.getTime() + 7 * 24 * 60 * 60 * 1000));
    const events = await calendar.listEvents(start, end);
    return { content: [{ type: 'text', text: JSON.stringify(events, null, 2) }] };
  }
);

server.tool(
  'search_events',
  'Searches events (within an optional date range, default next 90 days) whose title or ' +
    'location contains the given text (case-insensitive).',
  {
    query: z.string().describe('Text to search for in event title/location.'),
    startDate: z.string().optional().describe('ISO date/time. Defaults to now.'),
    endDate: z.string().optional().describe('ISO date/time. Defaults to 90 days after startDate.'),
  },
  async ({ query, startDate, endDate }) => {
    const start = parseDateOrDefault(startDate, new Date());
    const end = parseDateOrDefault(endDate, new Date(start.getTime() + 90 * 24 * 60 * 60 * 1000));
    const events = await calendar.listEvents(start, end);
    const needle = query.toLowerCase();
    const matches = events.filter(
      e => e.title.toLowerCase().includes(needle) || e.location?.toLowerCase().includes(needle)
    );
    return { content: [{ type: 'text', text: JSON.stringify(matches, null, 2) }] };
  }
);

const transport = new StdioServerTransport();
await server.connect(transport);
