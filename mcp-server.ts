import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";
import { $ } from "bun";
import TurndownService from "turndown";
import { marked } from "marked";

// Convert markdown to Apple Notes-friendly HTML.
// Apple Notes collapses <p> margins, so we add a <br> after each
// closing </p> to get visible paragraph spacing.
function markdownToNotesHtml(md: string): string {
  const html = marked(md) as string;
  return html
    .replace(/<\/p>/g, "</p><br>")
    .replace(/<pre>/g, "<br><pre>")
    .replace(/<\/pre>/g, "</pre><br>");
}

// JXA script to list all notes (no body — fast)
const listJxa = `
var app = Application("Notes");
var results = [];
function walkFolder(folder, path, account) {
  var noteCount = folder.notes.length;
  for (var i = 0; i < noteCount; i++) {
    var note = folder.notes[i];
    results.push({
      name: note.name(),
      folder: path,
      account: account,
      creationDate: note.creationDate().toISOString(),
      modificationDate: note.modificationDate().toISOString()
    });
  }
  try {
    var subCount = folder.folders.length;
    for (var j = 0; j < subCount; j++) {
      var sub = folder.folders[j];
      walkFolder(sub, path + "/" + sub.name(), account);
    }
  } catch(e) {}
}
app.accounts().forEach(function(account) {
  var accName = account.name();
  account.folders().forEach(function(folder) {
    walkFolder(folder, folder.name(), accName);
  });
});
JSON.stringify(results);
`;

// JXA script to get notes by name (and optionally folder).
// Returns an array of all matches so we can detect ambiguity.
function getJxa(name: string, folder?: string): string {
  const escapedName = name.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
  const folderFilter = folder
    ? `&& entry.folder === "${folder.replace(/\\/g, "\\\\").replace(/"/g, '\\"')}"`
    : "";
  return `
var app = Application("Notes");
var results = [];
function walkFolder(folder, path, account) {
  var noteCount = folder.notes.length;
  for (var i = 0; i < noteCount; i++) {
    var note = folder.notes[i];
    var entry = {
      name: note.name(),
      folder: path,
      account: account,
      creationDate: note.creationDate().toISOString(),
      modificationDate: note.modificationDate().toISOString(),
      body: note.body()
    };
    if (entry.name === "${escapedName}" ${folderFilter}) {
      results.push(entry);
    }
  }
  try {
    var subCount = folder.folders.length;
    for (var j = 0; j < subCount; j++) {
      var sub = folder.folders[j];
      walkFolder(sub, path + "/" + sub.name(), account);
    }
  } catch(e) {}
}
app.accounts().forEach(function(account) {
  var accName = account.name();
  account.folders().forEach(function(folder) {
    walkFolder(folder, folder.name(), accName);
  });
});
JSON.stringify(results);
`;
}

// Turndown setup — same config as export-notes.ts
const turndown = new TurndownService({
  headingStyle: "atx",
  codeBlockStyle: "fenced",
  bulletListMarker: "-",
});

turndown.addRule("div-newlines", {
  filter: "div",
  replacement(content) {
    return "\n" + content;
  },
});

// Strip data-URI images from HTML before converting
const DATA_URI_RE = /\s*<img[^>]*src="data:[^"]*"[^>]*>\s*/g;

function htmlToMarkdown(html: string): string {
  return turndown.turndown(html.replace(DATA_URI_RE, ""));
}

function buildFrontmatter(note: {
  name: string;
  creationDate: string;
  modificationDate: string;
  folder: string;
  account: string;
}): string {
  return [
    "---",
    `title: "${note.name.replace(/"/g, '\\"')}"`,
    `created: ${note.creationDate}`,
    `modified: ${note.modificationDate}`,
    `folder: ${note.folder}`,
    `account: ${note.account}`,
    "---",
    "",
  ].join("\n");
}

// MCP server setup
const server = new McpServer({
  name: "apple-notes",
  version: "1.0.0",
});

server.tool(
  "list_notes",
  "List all Apple Notes with metadata. Optionally filter by name or folder.",
  { search: z.string().optional().describe("Case-insensitive substring filter on note name or folder") },
  async ({ search }) => {
    const raw = await $`osascript -l JavaScript -e ${listJxa}`.text();
    let notes = JSON.parse(raw.trim()) as Array<{
      name: string;
      folder: string;
      account: string;
      creationDate: string;
      modificationDate: string;
    }>;

    if (search) {
      const lower = search.toLowerCase();
      notes = notes.filter((n) =>
        n.name.toLowerCase().includes(lower) ||
        n.folder.toLowerCase().includes(lower),
      );
    }

    const result = notes.map((n) => ({
      name: n.name,
      folder: n.folder,
      account: n.account,
      created: n.creationDate,
      modified: n.modificationDate,
    }));

    return { content: [{ type: "text" as const, text: JSON.stringify(result, null, 2) }] };
  },
);

server.tool(
  "get_note",
  "Get a single Apple Note as markdown with YAML frontmatter.",
  {
    name: z.string().describe("Exact note name"),
    folder: z.string().optional().describe("Folder path to disambiguate (e.g. 'Notes/Subfolder')"),
  },
  async ({ name, folder }) => {
    const raw = await $`osascript -l JavaScript -e ${getJxa(name, folder)}`.text();
    const matches = JSON.parse(raw.trim()) as Array<any>;

    if (matches.length === 0) {
      return { content: [{ type: "text" as const, text: `Note "${name}" not found.` }], isError: true };
    }

    if (matches.length > 1) {
      const folders = matches.map((n) => `  - ${n.folder} (${n.account})`).join("\n");
      return {
        content: [{ type: "text" as const, text: `Multiple notes named "${name}" found. Specify a folder to disambiguate:\n${folders}` }],
        isError: true,
      };
    }

    const note = matches[0];
    const markdown = htmlToMarkdown(note.body);
    const text = buildFrontmatter(note) + markdown + "\n";

    return { content: [{ type: "text" as const, text }] };
  },
);

// Escape a string for embedding inside a JXA double-quoted string literal
function escJxa(s: string): string {
  return s
    .replace(/\\/g, "\\\\")
    .replace(/"/g, '\\"')
    .replace(/\n/g, "\\n")
    .replace(/\r/g, "\\r");
}

function createJxa(title: string, body: string, folder?: string, account?: string): string {
  return `
var app = Application("Notes");
var acc = ${account ? `app.accounts.byName("${escJxa(account)}")` : "app.accounts[0]"};
var folder = ${folder ? `acc.folders.byName("${escJxa(folder)}")` : 'acc.folders.byName("Notes")'};
var note = app.Note({name: "${escJxa(title)}", body: "${escJxa(body)}"});
folder.notes.push(note);
JSON.stringify({name: "${escJxa(title)}", folder: folder.name(), account: acc.name()});
`;
}

server.tool(
  "create_note",
  "Create a new Apple Note from markdown content.",
  {
    title: z.string().describe("Note title"),
    markdown: z.string().describe("Note body in markdown"),
    folder: z.string().optional().describe("Target folder name (defaults to 'Notes')"),
    account: z.string().optional().describe("Target account name (defaults to first account)"),
  },
  async ({ title, markdown, folder, account }) => {
    try {
      const html = markdownToNotesHtml(markdown);
      const raw = await $`osascript -l JavaScript -e ${createJxa(title, html, folder, account)}`.text();
      const result = JSON.parse(raw.trim());

      return {
        content: [{ type: "text" as const, text: `Created note "${result.name}" in ${result.folder} (${result.account})` }],
      };
    } catch (e: any) {
      return { content: [{ type: "text" as const, text: `Failed to create note: ${e.message}` }], isError: true };
    }
  },
);

function appendJxa(name: string, newHtml: string, folder?: string): string {
  const folderFilter = folder
    ? `&& path === "${escJxa(folder)}"`
    : "";
  return `
var app = Application("Notes");
var matches = [];
function walkFolder(folder, path, account) {
  var noteCount = folder.notes.length;
  for (var i = 0; i < noteCount; i++) {
    var note = folder.notes[i];
    if (note.name() === "${escJxa(name)}" ${folderFilter}) {
      matches.push({ref: note, folder: path, account: account});
    }
  }
  try {
    var subCount = folder.folders.length;
    for (var j = 0; j < subCount; j++) {
      var sub = folder.folders[j];
      walkFolder(sub, path + "/" + sub.name(), account);
    }
  } catch(e) {}
}
app.accounts().forEach(function(account) {
  var accName = account.name();
  account.folders().forEach(function(folder) {
    walkFolder(folder, folder.name(), accName);
  });
});
if (matches.length === 0) {
  JSON.stringify({error: "not_found"});
} else if (matches.length > 1) {
  JSON.stringify({error: "ambiguous", folders: matches.map(function(m) { return m.folder + " (" + m.account + ")"; })});
} else {
  var note = matches[0].ref;
  var existing = note.body();
  note.body = existing + "<br>" + "${escJxa(newHtml)}";
  JSON.stringify({name: note.name(), folder: matches[0].folder, account: matches[0].account});
}
`;
}

server.tool(
  "add_to_note",
  "Append markdown content to the end of an existing Apple Note. Preserves existing formatting.",
  {
    name: z.string().describe("Exact note name"),
    markdown: z.string().describe("Markdown content to append"),
    folder: z.string().optional().describe("Folder path to disambiguate (e.g. 'Notes/Subfolder')"),
  },
  async ({ name, markdown, folder }) => {
    try {
      const html = markdownToNotesHtml(markdown);
      const raw = await $`osascript -l JavaScript -e ${appendJxa(name, html, folder)}`.text();
      const result = JSON.parse(raw.trim());

      if (result.error === "not_found") {
        return { content: [{ type: "text" as const, text: `Note "${name}" not found.` }], isError: true };
      }
      if (result.error === "ambiguous") {
        const folders = result.folders.map((f: string) => `  - ${f}`).join("\n");
        return {
          content: [{ type: "text" as const, text: `Multiple notes named "${name}" found. Specify a folder to disambiguate:\n${folders}` }],
          isError: true,
        };
      }

      return {
        content: [{ type: "text" as const, text: `Appended to "${result.name}" in ${result.folder} (${result.account})` }],
      };
    } catch (e: any) {
      return { content: [{ type: "text" as const, text: `Failed to append to note: ${e.message}` }], isError: true };
    }
  },
);

const transport = new StdioServerTransport();
await server.connect(transport);
console.error("apple-notes MCP server running on stdio");
