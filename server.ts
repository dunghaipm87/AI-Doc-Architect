import express from "express";
import { createServer as createViteServer } from "vite";
import path from "path";
import axios from "axios";
import * as cheerio from "cheerio";
import cors from "cors";
import puppeteer from 'puppeteer-core';
import chromium from '@sparticuz/chromium-min';

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(cors());
  app.use(express.json());

  // Helper to fetch with Puppeteer (for JS-heavy sites)
  async function fetchWithPuppeteer(url: string) {
    let browser = null;
    try {
      browser = await puppeteer.launch({
        args: chromium.args,
        defaultViewport: { width: 1280, height: 720 },
        executablePath: await chromium.executablePath(),
        headless: true,
      });

      const page = await browser.newPage();
      await page.setUserAgent('Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36');
      
      // Wait for network to be idle
      await page.goto(url, { waitUntil: 'networkidle2', timeout: 30000 });
      
      // Get the rendered HTML
      const content = await page.content();
      return content;
    } catch (error) {
      console.error("Puppeteer fetch failed:", error);
      return null;
    } finally {
      if (browser) await browser.close();
    }
  }

  // API to discover links in a page
  app.post("/api/discover-links", async (req, res) => {
    const { url } = req.body;
    if (!url) {
      return res.status(400).json({ error: "URL is required" });
    }

    try {
      let html = "";
      // Try axios first for speed
      try {
        const response = await axios.get(url, {
          headers: {
            'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
          },
          timeout: 10000
        });
        html = response.data;
      } catch (e) {
        // Fallback to puppeteer if axios fails
        html = await fetchWithPuppeteer(url) || "";
      }

      if (!html) throw new Error("Failed to load page content");

      const $ = cheerio.load(html);
      const baseUrl = new URL(url);
      const links: { title: string; url: string }[] = [];

      // Smart discovery: Target common sidebar/navigation selectors first
      const sidebarSelectors = [
        '.supportMain-menu',
        '#supportMain-menu',
        'aside', 
        'nav', 
        '[class*="sidebar"]', 
        '[class*="menu"]', 
        '[class*="navigation"]',
        '[id*="sidebar"]',
        '[id*="menu"]'
      ];

      let container: any = $('body');
      
      for (const selector of sidebarSelectors) {
        const found = $(selector);
        if (found.length > 0) {
          container = found;
          break;
        }
      }

      container.find('a').each((_, element) => {
        const href = $(element).attr('href');
        const title = $(element).text().trim();
        
        if (href && title && title.length > 2) {
          try {
            const absoluteUrl = new URL(href, url).toString();
            if (new URL(absoluteUrl).hostname === baseUrl.hostname && 
                !absoluteUrl.includes('#') && 
                !links.some(l => l.url === absoluteUrl)) {
              
              const excludePatterns = ['/login', '/register', '/contact', '/about', '/privacy', '/terms', 'facebook.com', 'youtube.com', 'zalo.me'];
              if (!excludePatterns.some(p => absoluteUrl.toLowerCase().includes(p))) {
                links.push({ title, url: absoluteUrl });
              }
            }
          } catch (e) {}
        }
      });

      res.json({ links });
    } catch (error: any) {
      console.error("Error discovering links:", error.message);
      res.status(500).json({ error: "Failed to discover links" });
    }
  });

  // API to fetch URL content
  app.post("/api/fetch-url", async (req, res) => {
    const { url } = req.body;
    if (!url) {
      return res.status(400).json({ error: "URL is required" });
    }

    console.log(`[Fetch] Starting fetch for: ${url}`);

    try {
      let html = "";
      let method = "axios";
      
      // Try axios first for speed
      try {
        const response = await axios.get(url, {
          headers: {
            'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8',
            'Accept-Language': 'en-US,en;q=0.9,vi;q=0.8',
          },
          timeout: 10000
        });
        html = response.data;
        console.log(`[Fetch] Axios successful. HTML length: ${html.length}`);
      } catch (e: any) {
        method = "puppeteer";
        console.log(`[Fetch] Axios failed (${e.message}), trying Puppeteer...`);
        html = await fetchWithPuppeteer(url) || "";
        if (html) {
          console.log(`[Fetch] Puppeteer successful. HTML length: ${html.length}`);
        } else {
          console.error(`[Fetch] Puppeteer also failed.`);
        }
      }

      if (!html) {
        return res.status(500).json({ error: "Failed to load page content after multiple attempts." });
      }

      const $ = cheerio.load(html);

      // Remove script and style elements
      $('script, style, nav, footer, header, noscript, iframe, .header, .footer, .sidebar, .menu').remove();

      const contentSelectors = [
        'article', 'main', '.content', '#content', '.post-content', '.entry-content', 
        '.support-content', '.kb-article', '.article-detail', '.post-detail', 
        '.news-detail', '.blog-detail', '.main-content', '#main-content'
      ];
      
      let mainContent = "";
      let usedSelector = "none";
      
      for (const selector of contentSelectors) {
        const found = $(selector);
        if (found.length > 0) {
          let bestMatch = "";
          found.each((_, el) => {
            const text = $(el).text().trim();
            if (text.length > bestMatch.length) bestMatch = text;
          });
          if (bestMatch.length > 100) {
            mainContent = bestMatch;
            usedSelector = selector;
            break;
          }
        }
      }

      if (!mainContent || mainContent.length < 200) {
        console.log(`[Fetch] Specific selectors failed or too short. Falling back to paragraphs/body.`);
        const paragraphs = $('p').map((_, el) => $(el).text()).get().join(' ');
        if (paragraphs.length > 200) {
          mainContent = paragraphs;
          usedSelector = "paragraphs";
        } else {
          mainContent = $('body').text();
          usedSelector = "body";
        }
      }

      const cleanText = mainContent.replace(/\s+/g, ' ').trim();
      console.log(`[Fetch] Extraction complete. Method: ${method}, Selector: ${usedSelector}, Clean text length: ${cleanText.length}`);

      if (!cleanText || cleanText.length < 50) {
        return res.status(422).json({ error: "Could not extract meaningful content. The site might be blocking automated access." });
      }

      res.json({ text: cleanText });
    } catch (error: any) {
      console.error("[Fetch] Error:", error.message);
      res.status(500).json({ error: "Failed to fetch URL content" });
    }
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
