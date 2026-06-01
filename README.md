# Deck Generator — the simple version (first run)

No skill to upload. Your brand lives in one file. You need: your Anthropic API key, and Node installed.

## Run it on your laptop
1. Install Node (one installer): https://nodejs.org  → download the **LTS** version → run it → click through.
2. Put this folder somewhere easy to find, like your Desktop.
3. Make a copy of `.env.local.example`, rename the copy to `.env.local`, and paste your key into it.
4. Open a terminal **in this folder** and run:
   ```
   npm install
   npm run dev
   ```
5. Open http://localhost:8000 in your browser. Type a topic, press the button, get a deck.

## Make it on brand
Open `app/api/generate/route.ts`, find the block marked “✏️ EDIT YOUR BRAND HERE,”
put in your real colors/fonts/tone, save, and refresh. That’s it.

## Later
When you want the full template-driven version, that’s the custom-skill setup we discussed —
but get this one working and making decks first.
