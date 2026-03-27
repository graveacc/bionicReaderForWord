# Bionic Reader for Microsoft Word

A Microsoft Word add-in that applies **bionic reading** formatting to your documents, helping you read faster by bolding the first few letters of each word.

Powered by [text-vide](https://www.npmjs.com/package/text-vide).

## How It Works

Bionic Reading highlights the beginning of each word, creating artificial fixation points that guide your eyes through text more efficiently. Your brain fills in the rest of the word automatically, resulting in faster and more comfortable reading.

**Example:** **Bio**nic **Rea**ding **hel**ps **yo**u **rea**d **fas**ter.

## Features

- **Adjustable fixation strength** — Choose from 5 levels (light to maximum) to control how many letters are bolded
- **Apply to selection or full document** — Format just what you need
- **Live preview** — See the effect before applying
- **Remove formatting** — One-click to remove bionic bold formatting
- **Batch processing** — Handles large documents efficiently

## Getting Started

### Prerequisites

- [Node.js](https://nodejs.org/) (v16 or later)
- Microsoft Word (Desktop or Web)

### Install Dependencies

```bash
npm install
```

### Start the Development Server

```bash
npm run dev-server
```

This starts a local HTTPS server at `https://localhost:3000`.

### Sideload the Add-in

#### Word on Windows/Mac

```bash
npm run start
```

This will start the dev server and sideload the add-in into Word.

#### Word on the Web

1. Open Word Online
2. Go to **Insert** → **Office Add-ins** → **Upload My Add-in**
3. Upload the `manifest.xml` file
4. The **Bionic Reader** button will appear on the Home tab

### Build for Production

```bash
npm run build
```

Output is placed in the `dist/` folder.

## Usage

1. Open a Word document
2. Click the **Bionic Reader** button on the Home tab
3. Choose your **Fixation Strength** (how many letters to bold)
4. Select **Apply To** scope (selected text or entire document)
5. Click **Apply Bionic Reading**
6. To undo, click **Remove Formatting**

## Project Structure

```
word-bionic-reader/
├── assets/              # Add-in icons
├── src/
│   └── taskpane/
│       ├── taskpane.html   # Task pane UI
│       ├── taskpane.css    # Styles
│       └── taskpane.js     # Core logic (text-vide + Office.js)
├── manifest.xml         # Office Add-in manifest
├── webpack.config.js    # Webpack configuration
└── package.json
```

## License

MIT
