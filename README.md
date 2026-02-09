# Universal Adaptive Slide Generator

A powerful Python tool that converts any CSV/Excel file into a high-end, Marp-compatible Markdown presentation with adaptive intelligence, strategic insights, and Swiss International Design.

## Features

✨ **Adaptive Intelligence**
- Automatically detects report domain (SEO, Performance Marketing, Social Media, etc.)
- Maps raw column headers to standard metric keys
- Generates strategic insight blocks (Observation, Implication, Action) using LLM

🎨 **Swiss International Design**
- Clean, minimalist typography using Inter font
- Fluid, responsive scaling with `clamp()` CSS
- Professional color scheme: #F2F2F2 (BG), #1A1A1A (Text), #FF4500 (Accent)
- Asymmetric layouts using CSS Grid
- High-impact metric callouts and AI Strategy cards

📊 **Interactive Visualizations**
- Chart.js integration for responsive charts
- Bar charts for top performers
- Doughnut charts for distribution analysis
- Fully interactive and mobile-responsive

📤 **Sharing & Export**
- Share header with "Copy Viewable Link" button (ready for S3/Vercel integration)
- "Download PDF" button with print-optimized CSS
- Liquid, fully responsive layout for mobile and desktop

## Installation

1. **Install Python dependencies:**
```bash
pip install -r requirements.txt
```

2. **Set up OpenAI API Key:**
```bash
export OPENAI_API_KEY="your-api-key-here"
```

Or pass it directly when running:
```bash
python generate_slides.py --api-key "your-api-key-here"
```

3. **Install Marp Extension in VS Code/Cursor:**
   - Open VS Code/Cursor
   - Go to Extensions (Cmd+Shift+X / Ctrl+Shift+X)
   - Search for "Marp for VS Code"
   - Install the extension by Marp team

## Usage

### Basic Usage

Simply run the script with your CSV/Excel file:

```bash
python generate_slides.py your_file.csv
```

The script will:
1. Auto-detect the report domain
2. Map columns to standard keys
3. Generate strategic insights
4. Create `presentation.md` with Marp syntax

### Auto-Detection

If you don't specify a file, the script will auto-detect CSV/Excel files in the current directory:

```bash
python generate_slides.py
```

### Custom Output Path

```bash
python generate_slides.py your_file.csv -o custom_name.md
```

## Web Interface (Upload → Download & Share)

You can run a local web app to upload CSV/Excel, generate a presentation, then **download** the `.md` file or **share a live public preview link** with others.

1. **Install dependencies** (includes Flask):  
   `pip3 install -r requirements.txt`  
   (On Mac/Linux use `pip3` and `python3` if `pip`/`python` are not found.)

2. **Set your API key** in `.env` (see Installation above).

3. **Start the server:**
   ```bash
   python3 app.py
   ```

4. **Open in browser:**  
   [http://localhost:5000](http://localhost:5000)

5. **Use the app:**
   - Drag & drop or choose a CSV/Excel file.
   - Wait for generation (uses OpenAI).
   - **Download** the presentation as `.md`.
   - **Copy link** or **Open live preview** to get a shareable URL (e.g. `http://localhost:5000/view/abc123`). Anyone with that link can view the slides in the browser (Previous/Next, keyboard arrows).

**Public preview:** The “view” link is valid as long as the server is running. For a permanent public URL (e.g. for teammates), deploy the app to a host (e.g. Vercel, Railway, or a VPS) and use that server’s URL instead of `localhost`.

## Viewing & Exporting Presentations

### Live Preview in VS Code/Cursor

1. Open the generated `presentation.md` file
2. Press `Cmd+Shift+P` (Mac) or `Ctrl+Shift+P` (Windows/Linux)
3. Type "Marp: Preview" and select it
4. A live preview will open in a new tab

### Export to PDF

1. With the preview open, press `Cmd+Shift+P` / `Ctrl+Shift+P`
2. Type "Marp: Export slide deck"
3. Select "PDF" format
4. Choose save location

### Export to PowerPoint (PPTX)

1. With the preview open, press `Cmd+Shift+P` / `Ctrl+Shift+P`
2. Type "Marp: Export slide deck"
3. Select "PowerPoint" format
4. Choose save location

### Export to HTML

1. With the preview open, press `Cmd+Shift+P` / `Ctrl+Shift+P`
2. Type "Marp: Export slide deck"
3. Select "HTML" format
4. The HTML file will include all Chart.js visualizations and can be hosted anywhere

## Presentation Structure

The generated presentation includes:

1. **Title Slide** - Report overview with key metrics
2. **Executive Summary** - High-level performance overview
3. **Visualization Slides** - Interactive Chart.js charts
4. **Strategic Insights** - AI-generated insights with:
   - 📊 Observation
   - 💡 Implication
   - 🎯 Action
5. **Top Performers Table** - Detailed campaign performance
6. **Thank You Slide** - Closing slide

## Customization

### Changing Colors

Edit the CSS variables in the generated `presentation.md`:

```css
:root {
  --bg-color: #F2F2F2;      /* Background */
  --text-color: #1A1A1A;    /* Text */
  --accent-color: #FF4500;  /* Accent */
}
```

### Adjusting Number of Insight Slides

Modify the `num_slides` parameter in `generate_slides.py`:

```python
num_slides = min(6, max(3, len(self.df) // 5))  # Change this line
```

### Using Different LLM Models

Change the `DEFAULT_LLM_MODEL` constant in `generate_slides.py`:

```python
DEFAULT_LLM_MODEL = "gpt-4o"  # For better quality (more expensive)
# or
DEFAULT_LLM_MODEL = "gpt-4o-mini"  # For faster/cheaper (default)
```

## Technical Details

### Supported File Formats
- CSV (`.csv`)
- Excel (`.xlsx`, `.xls`)

### Standard Column Mappings

The script automatically maps columns to standard keys:
- `spend`, `amount_spent`, `cost`
- `impressions`, `views`
- `clicks`, `link_clicks`
- `conversions`, `purchases`, `sales`
- `revenue`, `conversion_value`, `sales_value`
- `roas`, `roi`, `return_on_ad_spend`
- `ctr`, `click_through_rate`
- `cpc`, `cost_per_click`
- `cpm`, `cost_per_mille`
- `campaign_name`, `campaign`

### Chart Types

- **Bar Charts**: Top campaigns by spend/ROAS
- **Doughnut Charts**: Distribution by status/delivery
- **Line Charts**: (Can be added for time-series data)

## Troubleshooting

### "OpenAI API key required" Error

Make sure you've set the `OPENAI_API_KEY` environment variable or passed it via `--api-key` flag.

### Charts Not Displaying

Ensure you have internet connectivity as Chart.js is loaded from CDN. For offline use, download Chart.js locally and update the script tag path.

### Marp Preview Not Working

1. Ensure the Marp extension is installed and enabled
2. Check that the file has `.md` extension
3. Try reloading VS Code/Cursor window

### Export Issues

- PDF export requires Chromium (usually auto-installed with Marp)
- PPTX export may have limited styling support
- HTML export preserves all interactive features

## Example Output

The generated presentation includes:
- ✅ Responsive design (mobile & desktop)
- ✅ Interactive Chart.js visualizations
- ✅ Professional Swiss design aesthetic
- ✅ AI-generated strategic insights
- ✅ Print-optimized CSS for PDF export
- ✅ Share-ready HTML output

## License

MIT License - Feel free to use and modify for your projects.

## Contributing

Contributions welcome! Please feel free to submit a Pull Request.

---

**Built with ❤️ using Python, OpenAI GPT, Marp, and Chart.js**
