# hebrew-writing

A Claude skill for correct, natural Hebrew. Word documents and PowerPoint decks that don't come out reversed or with every word underlined as a spelling error, Hebrew that follows the rules of the Academy of the Hebrew Language, and wording that doesn't sound like AI or a translation. On first use, Claude asks you a few questions and builds a voice file, so the Hebrew it writes sounds like you.

## Installation

**In the Claude app or on claude.ai:** First make sure Code execution and file creation is turned on in Settings, under Capabilities. Skills don't work without it. Then go to Customize > Skills, click +, choose Create skill, then Upload a skill, and upload `hebrew-writing.zip` as is, without unzipping it. Download the file here: https://github.com/HadasLandesman/hebrew-writing/releases/latest

On a Mac, Safari unzips downloaded files automatically. If you got a folder instead of a zip file, right-click it and choose Compress.

**In Claude Code:** one command in the terminal:

```
git clone https://github.com/HadasLandesman/hebrew-writing ~/.claude/skills/hebrew-writing
```

Or copy the `hebrew-writing` folder into `~/.claude/skills/` yourself.

The skill was built and tested on Windows. It should also work on a Mac.

## First use

The first time you ask Claude to write something in Hebrew, it asks about 11 short questions. The most important one: paste 2-3 texts you wrote yourself. From these it builds `voice.md`, shows it to you for approval and saves it.

In the app and on claude.ai, an uploaded skill can't save files, so Claude gives you `voice.md` to download. The simplest option is to paste its content in Settings, under Your Claude, in the Instructions field (in the older interface: Account, Instructions for Claude). Project instructions work too. Don't save it in memory: Claude manages memory itself and may shorten the file. Without one of these, the interview repeats in every new chat.

## What's inside

- `SKILL.md` - instructions for Claude: the order of work, and the direction and language settings for Word, PowerPoint and PDF.
- `references/voice-setup.md` - the interview and how the voice file is built.
- `references/natural-writing.md` - what makes Hebrew sound human: words, sentences, structure and tone.
- `references/hebrew-correctness.md` - correctness rules, each with a link to the Academy of the Hebrew Language.
- `scripts/` - three scripts: one fixes Word files, one fixes PowerPoint decks, and one checks both before delivery. They require Python and `lxml`, which are already installed in the Claude app and on claude.ai.

The skill's own files are in Hebrew, because they cover Hebrew writing and the questions Claude asks you in Hebrew.
