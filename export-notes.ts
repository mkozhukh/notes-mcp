import { $ } from "bun";
import { mkdir, writeFile } from "fs/promises";
import { join, resolve } from "path";
import { parseArgs } from "util";
import TurndownService from "turndown";

const { values } = parseArgs({
	args: Bun.argv.slice(2),
	options: {
		output: { type: "string", short: "o", default: join(import.meta.dir, "exported") },
	},
});

const OUTPUT_DIR = resolve(values.output!);
const IMAGES_DIR = join(OUTPUT_DIR, "images");

const jxa = `
var app = Application("Notes");
var results = [];

function walkFolder(folder, path, account) {
  var noteCount = folder.notes.length;
  for (var i = 0; i < noteCount; i++) {
    var note = folder.notes[i];
    results.push({
      name: note.name(),
      body: note.body(),
      creationDate: note.creationDate().toISOString(),
      modificationDate: note.modificationDate().toISOString(),
      folder: path,
      account: account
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

interface AppleNote {
	name: string;
	body: string;
	creationDate: string;
	modificationDate: string;
	folder: string;
	account: string;
}

function sanitizeFilename(name: string): string {
	return name
		.replace(/[\/\\:*?"<>|]/g, "-")
		.replace(/\s+/g, " ")
		.trim()
		.slice(0, 200);
}

const DATA_URI_RE = /src="data:(image\/(png|jpeg|gif|tiff|bmp|webp));base64,([^"]+)"/g;

async function extractAndSaveImages(
	html: string,
	noteSlug: string,
	relativeToImages: string,
): Promise<string> {
	let imgIndex = 0;
	const replacements: [string, string][] = [];

	for (const match of html.matchAll(DATA_URI_RE)) {
		const [fullSrc, , ext, base64Data] = match;
		imgIndex++;
		const imgFilename = `${noteSlug}-${imgIndex}.${ext}`;
		const imgPath = join(IMAGES_DIR, imgFilename);
		const buffer = Buffer.from(base64Data, "base64");
		await writeFile(imgPath, buffer);
		replacements.push([fullSrc, `src="${relativeToImages}/${imgFilename}"`]);
	}

	let result = html;
	for (const [from, to] of replacements) {
		result = result.replace(from, to);
	}
	return result;
}

function buildFrontmatter(note: AppleNote): string {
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

async function main() {
	console.log("Fetching notes from Apple Notes...");
	const raw = await $`osascript -l JavaScript -e ${jxa}`.text();
	const notes: AppleNote[] = JSON.parse(raw.trim());
	console.log(`Found ${notes.length} notes`);

	const turndown = new TurndownService({
		headingStyle: "atx",
		codeBlockStyle: "fenced",
		bulletListMarker: "-",
	});

	// Apple Notes wraps everything in <div> — treat them as line breaks
	turndown.addRule("div-newlines", {
		filter: "div",
		replacement(content) {
			return "\n" + content;
		},
	});

	await mkdir(OUTPUT_DIR, { recursive: true });
	await mkdir(IMAGES_DIR, { recursive: true });

	let saved = 0;
	let images = 0;
	const usedNames = new Set<string>();

	for (const note of notes) {
		const folderParts = note.folder.split("/").map(sanitizeFilename);
		const noteDir = join(OUTPUT_DIR, ...folderParts);
		await mkdir(noteDir, { recursive: true });

		// compute relative path from note dir back to images/
		const depth = folderParts.length;
		const relativeToImages = Array(depth).fill("..").join("/") + "/images";

		let filename = sanitizeFilename(note.name);
		const dedupeKey = join(...folderParts, filename).toLowerCase();
		if (usedNames.has(dedupeKey)) {
			let i = 2;
			while (usedNames.has(`${dedupeKey}-${i}`)) i++;
			filename = `${filename}-${i}`;
		}
		usedNames.add(dedupeKey);

		const htmlWithLocalImages = await extractAndSaveImages(
			note.body,
			filename,
			relativeToImages,
		);
		images += (htmlWithLocalImages.match(/src="[^"]*\/images\//g) || []).length;

		const markdown = turndown.turndown(htmlWithLocalImages);
		const content = buildFrontmatter(note) + markdown + "\n";
		const filePath = join(noteDir, `${filename}.md`);

		await writeFile(filePath, content, "utf-8");
		saved++;
	}

	console.log(`Exported ${saved} notes (${images} images) to ${OUTPUT_DIR}`);
}

main().catch((err) => {
	console.error("Export failed:", err);
	process.exit(1);
});
