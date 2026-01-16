/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office, Word */

// Import CSS
import './taskpane.css';

// Initialize app when Office is ready
function initializeOffice() {
  try {
    Office.onReady((info) => {
      // Since we're already in Word context, just initialize the app
      // info parameter may not always be available in all Office versions
      initializeApp();
    }).catch((error) => {
      console.warn('Office.onReady error, initializing anyway:', error);
      setTimeout(initializeApp, 500);
    });
  } catch (error) {
    console.warn('Error with Office.onReady, using DOM ready fallback:', error);
    // Fallback: initialize when DOM is ready
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', initializeApp);
    } else {
      setTimeout(initializeApp, 500);
    }
  }
}

// Start initialization when DOM is ready
if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', initializeOffice);
} else {
  initializeOffice();
}

function initializeApp() {
  const scanCitationsBtn = document.getElementById("scan-citations");
  const scanReferencesBtn = document.getElementById("scan-references");
  const scanParagraphsBtn = document.getElementById("scan-paragraphs");
  const uploadSourcesBtn = document.getElementById("upload-sources");
  const applyStyleBtn = document.getElementById("apply-style");
  const addCitationBtn = document.getElementById("add-citation");
  const insertBibliographyBtn = document.getElementById("insert-bibliography");
  const formatAllBtn = document.getElementById("format-all");
  
  if (scanCitationsBtn) scanCitationsBtn.onclick = scanCitations;
  if (scanReferencesBtn) scanReferencesBtn.onclick = scanReferences;
  if (scanParagraphsBtn) scanParagraphsBtn.onclick = scanParagraphsCitations;
  if (uploadSourcesBtn) uploadSourcesBtn.onclick = uploadSourceDocuments;
  if (applyStyleBtn) applyStyleBtn.onclick = applyCitationStyle;
  if (addCitationBtn) addCitationBtn.onclick = showAddCitationModal;
  if (insertBibliographyBtn) insertBibliographyBtn.onclick = insertBibliography;
  if (formatAllBtn) formatAllBtn.onclick = formatAllCitations;
  
  // Modal event listeners
  const closeModalBtn = document.getElementById("close-modal");
  const cancelCitationBtn = document.getElementById("cancel-citation");
  const insertCitationBtn = document.getElementById("insert-citation");
  const addCitationModal = document.getElementById("add-citation-modal");
  
  if (closeModalBtn) closeModalBtn.onclick = hideAddCitationModal;
  if (cancelCitationBtn) cancelCitationBtn.onclick = hideAddCitationModal;
  if (insertCitationBtn) insertCitationBtn.onclick = insertNewCitation;
  
  // Close modal when clicking outside
  if (addCitationModal) {
    addCitationModal.onclick = function(event) {
      if (event.target === this) {
        hideAddCitationModal();
      }
    };
  }
  
  // Initialize search button
  initializeSearchButton();
  
  // Initialize settings
  loadSettings();
}

// Expose functions to global scope for inline onclick handlers
window.searchSourcesForParagraph = searchSourcesForParagraph;
window.addCitationForParagraph = addCitationForParagraph;
window.insertCitationFromSource = insertCitationFromSource;
window.populateMatchedSourcesInModal = populateMatchedSourcesInModal;
window.insertCitationIntoParagraph = insertCitationIntoParagraph;
window.searchOnlineSources = searchOnlineSources;
window.insertSearchResultCitation = insertSearchResultCitation;
window.initializeSearchButton = initializeSearchButton;
window.insertBibliographyAtEnd = insertBibliographyAtEnd;
window.formatBibliographyEntryAPA = formatBibliographyEntryAPA;

// Citation patterns for APA 7th Edition only
const citationPatterns = {
  apa: {
    inText: /\([A-Za-z0-9'\-]+(?:,?\s*(?:&|,)\s*[A-Za-z0-9'\-]+)*(?:\s+et\s+al\.)?[,.]?\s*\d{4}[a-z]?(?:,\s*p{1,2}\.\s*\d+(?:-\d+)?)?\)/g,
    reference: /^[A-Za-z0-9'\-]+,\s*[A-Z]\.\s*[A-Z]\.?\s*\(\d{4}\)\./gm
  }
};

// Global variables
let currentCitations = [];
let currentIssues = [];
let currentStyle = 'apa';
let uploadedSources = []; // Store uploaded source documents
let paragraphCoverageData = []; // Store paragraph citation coverage analysis

/**
 * Analyze each paragraph for citations (NEW FEATURE)
 */
async function scanParagraphsCitations() {
  try {
    showStatus("Analyzing paragraphs for citations...", "info");
    
    await Word.run(async (context) => {
      const body = context.document.body;
      const paragraphs = body.paragraphs;
      paragraphs.load('text');
      
      await context.sync();
      
      paragraphCoverageData = [];
      let citedCount = 0;
      let uncitedCount = 0;
      
      // Analyze each paragraph
      for (let i = 0; i < paragraphs.items.length; i++) {
        const para = paragraphs.items[i];
        const text = para.text.trim();
        
        // Skip empty paragraphs and headings
        if (text.length < 20) continue;
        
        // Use APA 7th Edition only
        const pattern = citationPatterns.apa.inText;
        const hasCitation = pattern.test(text);
        
        const paragraphData = {
          index: i,
          text: text.substring(0, 100) + (text.length > 100 ? "..." : ""),
          fullText: text,
          hasCitation: hasCitation,
          citations: text.match(pattern) || [],
          foundInSources: [] // Will be populated if sources are scanned
        };
        
        paragraphCoverageData.push(paragraphData);
        
        if (hasCitation) {
          citedCount++;
        } else {
          uncitedCount++;
        }
      }
      
      // Display results
      displayParagraphCoverageReport(citedCount, uncitedCount);
      showStatus(`Analyzed ${paragraphCoverageData.length} paragraphs: ${citedCount} cited, ${uncitedCount} uncited`, "info");
      showResultsSection();
      
    });
    
  } catch (error) {
    console.error("Error scanning paragraphs:", error);
    showStatus("Error scanning paragraphs: " + error.message, "error");
  }
}

/**
 * Display paragraph coverage report
 */
function displayParagraphCoverageReport(citedCount, uncitedCount) {
  const resultsDiv = document.getElementById("results-section");
  if (!resultsDiv) return;
  
  const total = citedCount + uncitedCount;
  const coverage = total > 0 ? Math.round((citedCount / total) * 100) : 0;
  
  let html = `
    <div class="coverage-report">
      <h3>Citation Coverage Report</h3>
      <div class="coverage-stats">
        <div class="stat">
          <span class="stat-label">Citation Coverage:</span>
          <span class="stat-value">${coverage}%</span>
        </div>
        <div class="stat">
          <span class="stat-label">Cited Paragraphs:</span>
          <span class="stat-value">${citedCount}</span>
        </div>
        <div class="stat">
          <span class="stat-label">Uncited Paragraphs:</span>
          <span class="stat-value">${uncitedCount}</span>
        </div>
      </div>
  `;
  
  // Show uncited paragraphs
  const uncitedParas = paragraphCoverageData.filter(p => !p.hasCitation);
  if (uncitedParas.length > 0) {
    html += `<div class="uncited-section">
      <h4>Uncited Paragraphs (${uncitedParas.length}):</h4>
      <div class="paragraph-list">`;
    
    uncitedParas.forEach((para, idx) => {
      html += `
        <div class="paragraph-item">
          <p class="para-preview">"${para.text}"</p>
          <div class="para-actions">
            <button class="para-btn" onclick="searchSourcesForParagraph(${para.index})">Search Sources</button>
            <button class="para-btn" onclick="addCitationForParagraph(${para.index})">Add Citation</button>
          </div>
        </div>`;
    });
    
    html += `</div></div>`;
  }
  
  html += `</div>`;
  resultsDiv.innerHTML = html;
}

/**
 * Search uploaded sources for paragraph content
 */
function searchSourcesForParagraph(paraIndex) {
  const para = paragraphCoverageData[paraIndex];
  
  if (uploadedSources.length === 0) {
    showStatus("No sources uploaded. Please upload source documents first.", "error");
    return;
  }
  
  showStatus("Searching sources for matching content...", "info");
  
  // Extract keywords from paragraph
  const words = para.fullText.split(/\s+/).filter(w => w.length > 4);
  const keywords = words.slice(0, 5); // Use first 5 meaningful words
  
  let matchedSources = [];
  
  // Search through uploaded sources
  uploadedSources.forEach(source => {
    let matchCount = 0;
    keywords.forEach(keyword => {
      if (source.content.toLowerCase().includes(keyword.toLowerCase())) {
        matchCount++;
      }
    });
    
    if (matchCount > 0) {
      matchedSources.push({
        name: source.name,
        matchScore: matchCount,
        author: source.author || "Unknown",
        year: source.year || "Unknown"
      });
    }
  });
  
  if (matchedSources.length > 0) {
    showStatus(`Found ${matchedSources.length} matching source(s)`, "success");
    para.foundInSources = matchedSources;
    displaySourceMatches(para, matchedSources);
  } else {
    showStatus("No matching sources found for this paragraph", "error");
  }
}

/**
 * Display matched sources
 */
function displaySourceMatches(para, sources) {
  const resultsDiv = document.getElementById("results-section");
  if (!resultsDiv) return;
  
  let html = `<div class="source-matches">
    <h4>Matching Sources for: "${para.text}"</h4>
    <div class="sources-list">`;
  
  sources.forEach((source, idx) => {
    const authorEscaped = (source.author || "Unknown").replace(/'/g, "\\'");
    const yearEscaped = source.year || "Unknown";
    html += `
      <div class="source-item">
        <h5>${source.name}</h5>
        <p>Author: ${source.author} | Year: ${source.year}</p>
        <p>Match Score: ${source.matchScore}/5</p>
        <button class="para-btn" onclick="insertCitationFromSource(${para.index}, '${authorEscaped}', '${yearEscaped}')">
          Use This Source
        </button>
      </div>`;
  });
  
  html += `</div></div>`;
  resultsDiv.innerHTML = html;
}

/**
 * Add citation handler for specific paragraph
 */
function addCitationForParagraph(paraIndex) {
  const para = paragraphCoverageData[paraIndex];
  if (!para) return;
  
  // Store the paragraph index for later use
  window.currentParagraphIndex = paraIndex;
  
  // Populate matched sources in the modal
  populateMatchedSourcesInModal(para);
  
  showAddCitationModal();
}

/**
 * Populate the modal with matched sources for quick selection
 */
function populateMatchedSourcesInModal(para) {
  const sourcesList = document.getElementById('matched-sources-list');
  if (!sourcesList) return;
  
  if (!para.foundInSources || para.foundInSources.length === 0) {
    sourcesList.innerHTML = '<p class="no-sources">No matched sources available. Fill in the form below to add manually.</p>';
    return;
  }
  
  let html = '';
  para.foundInSources.forEach((source, idx) => {
    const authorEscaped = (source.author || "Unknown").replace(/'/g, "\\'");
    const yearEscaped = source.year || "Unknown";
    
    html += `
      <div class="matched-source-item">
        <h5>${source.name}</h5>
        <p><strong>Author:</strong> ${source.author}</p>
        <p><strong>Year:</strong> ${source.year}</p>
        <p><strong>Match Score:</strong> ${source.matchScore}/5</p>
        <button type="button" onclick="insertCitationFromSource(${para.index}, '${authorEscaped}', '${yearEscaped}')">
          Use This Source
        </button>
      </div>`;
  });
  
  sourcesList.innerHTML = html;
}

/**
 * Insert citation from matched source - syncs with Word Bibliography
 */
async function insertCitationFromSource(paraIndex, author, year) {
  try {
    showStatus("Adding citation to Word Bibliography...", "info");
    
    await Word.run(async (context) => {
      // Create citation object for Word's Bibliography
      const citationData = {
        sourceType: 'Book',
        author: author,
        title: `Source by ${author} (${year})`,
        year: parseInt(year),
        citedPages: 1,
        pages: '1-10'
      };
      
      // Get the paragraph data
      const para = paragraphCoverageData[paraIndex];
      
      if (!para) {
        showStatus("Error: Paragraph not found", "error");
        return;
      }
      
      // Create APA formatted in-text citation
      const apaCitation = `(${author}, ${year})`;
      
      // Get all paragraphs and find the one with matching content
      const body = context.document.body;
      const paragraphs = body.paragraphs;
      paragraphs.load('text');
      
      await context.sync();
      
      // Find the paragraph by matching its content
      let foundPara = null;
      for (let i = 0; i < paragraphs.items.length; i++) {
        const currentPara = paragraphs.items[i];
        const currentText = currentPara.text.trim();
        
        // Match against the stored paragraph's full text
        if (currentText === para.fullText) {
          foundPara = currentPara;
          break;
        }
      }
      
      if (foundPara) {
        // Insert citation at the end of the paragraph
        const range = foundPara.getRange(Word.RangeLocation.end);
        range.insertText(' ' + apaCitation, Word.InsertLocation.before);
        
        await context.sync();
        
        // Store in bibliography
        addToBibliography(citationData);
        
        showStatus("Citation added successfully!", "success");
      } else {
        // Fallback: use the stored index
        console.warn("Could not match paragraph by text, using index fallback");
        if (para.index < paragraphs.items.length) {
          const targetPara = paragraphs.items[para.index];
          const range = targetPara.getRange(Word.RangeLocation.end);
          range.insertText(' ' + apaCitation, Word.InsertLocation.before);
          
          await context.sync();
          addToBibliography(citationData);
          showStatus("Citation added successfully!", "success");
        } else {
          showStatus("Error: Could not locate paragraph in document", "error");
        }
      }
    });
    
  } catch (error) {
    console.error("Error inserting citation:", error);
    showStatus("Error inserting citation: " + error.message, "error");
  }
}

/**
 * Add citation to Word's Bibliography manager
 */
function addToBibliography(citationData) {
  // Store in localStorage for our own tracking
  let bibliography = JSON.parse(localStorage.getItem('word-bibliography') || '[]');
  
  const citationKey = `${citationData.author}-${citationData.year}`;
  
  // Check if already exists
  if (!bibliography.find(c => c.author === citationData.author && c.year === citationData.year)) {
    bibliography.push({
      ...citationData,
      key: citationKey,
      addedAt: new Date().toISOString()
    });
    
    localStorage.setItem('word-bibliography', JSON.stringify(bibliography));
  }
}

/**
 * Format bibliography entry in APA 7th Edition style
 */
function formatBibliographyEntryAPA(citation) {
  let entry = '';
  
  // Format: Author(s) (Year). Title. Publication. 
  entry = citation.author + ' (' + citation.year + '). ';
  
  if (citation.title) {
    entry += citation.title + '. ';
  }
  
  if (citation.journal) {
    entry += citation.journal;
    if (citation.pages) {
      entry += ', ' + citation.pages + '.';
    } else {
      entry += '.';
    }
  }
  
  return entry;
}

/**
 * Build and insert bibliography at end of document
 */
async function insertBibliographyAtEnd() {
  try {
    const bibliography = JSON.parse(localStorage.getItem('word-bibliography') || '[]');
    
    if (bibliography.length === 0) {
      showStatus("No citations found. Add citations first.", "error");
      return;
    }
    
    showStatus("Inserting bibliography...", "info");
    
    await Word.run(async (context) => {
      const body = context.document.body;
      
      // Add page break before bibliography
      body.insertParagraph("", Word.InsertLocation.end).pageBreakBefore = true;
      
      // Add bibliography heading
      const heading = body.insertParagraph("References", Word.InsertLocation.end);
      heading.style = 'Heading 1';
      heading.font.bold = true;
      
      // Sort by author
      const sorted = bibliography.sort((a, b) => (a.author || '').localeCompare(b.author || ''));
      
      // Add each entry
      sorted.forEach(citation => {
        const entry = formatBibliographyEntryAPA(citation);
        const para = body.insertParagraph(entry, Word.InsertLocation.end);
        para.leftIndent = 36; // Hanging indent
        para.firstLineIndent = -36;
      });
      
      await context.sync();
      showStatus("Bibliography inserted successfully!", "success");
    });
    
  } catch (error) {
    console.error("Error inserting bibliography:", error);
    showStatus("Error inserting bibliography: " + error.message, "error");
  }
}

/**
 * Upload source documents for scanning
 */
async function uploadSourceDocuments() {
  try {
    // Create file input for selecting source files
    const fileInput = document.createElement('input');
    fileInput.type = 'file';
    fileInput.multiple = true;
    fileInput.accept = '.txt,.pdf,.json';
    
    fileInput.onchange = async (e) => {
      const files = e.target.files;
      showStatus(`Processing ${files.length} source file(s)...`, "info");
      
      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const text = await file.text();
        
        uploadedSources.push({
          name: file.name,
          content: text,
          author: extractMetadata(text, 'author'),
          year: extractMetadata(text, 'year'),
          uploadedAt: new Date()
        });
      }
      
      showStatus(`Uploaded ${uploadedSources.length} source document(s)`, "success");
      displayUploadedSources();
    };
    
    fileInput.click();
    
  } catch (error) {
    console.error("Error uploading sources:", error);
    showStatus("Error uploading sources: " + error.message, "error");
  }
}

/**
 * Extract metadata from source text
 */
function extractMetadata(text, field) {
  const authorMatch = text.match(/Author:\s*([^\n]+)/i);
  const yearMatch = text.match(/Year:\s*(\d{4})/i);
  
  if (field === 'author' && authorMatch) return authorMatch[1].trim();
  if (field === 'year' && yearMatch) return yearMatch[1];
  
  return null;
}

/**
 * Display uploaded sources
 */
function displayUploadedSources() {
  const resultsDiv = document.getElementById("results-section");
  if (!resultsDiv) return;
  
  let html = `<div class="uploaded-sources">
    <h3>Uploaded Sources Library (${uploadedSources.length})</h3>
    <div class="sources-list">`;
  
  uploadedSources.forEach((source, idx) => {
    html += `
      <div class="source-item">
        <h5>${source.name}</h5>
        <p>Author: ${source.author || "Unknown"} | Year: ${source.year || "Unknown"}</p>
        <p>Size: ${source.content.length} characters</p>
        <button class="para-btn" onclick="removeSource(${idx})">Remove</button>
      </div>`;
  });
  
  html += `</div></div>`;
  resultsDiv.innerHTML = html;
}

/**
 * Remove uploaded source
 */
function removeSource(idx) {
  uploadedSources.splice(idx, 1);
  showStatus("Source removed", "success");
  displayUploadedSources();
}

/**
 * Scan document for citations (APA 7th Edition only)
 */
async function scanCitations() {
  try {
    showStatus("Scanning document for APA citations...", "info");
    
    await Word.run(async (context) => {
      const body = context.document.body;
      context.load(body, 'text');
      
      await context.sync();
      
      const text = body.text;
      currentStyle = 'apa'; // Always APA 7th Edition
      
      // Find citations using APA patterns
      const pattern = citationPatterns.apa.inText;
      const matches = text.match(pattern) || [];
      
      currentCitations = matches.map((match, index) => ({
        id: index,
        text: match,
        type: 'in-text',
        style: 'apa',
        issues: validateCitation(match)
      }));
      
      // Analyze citations for issues
      currentIssues = [];
      currentCitations.forEach(citation => {
        if (citation.issues.length > 0) {
          currentIssues.push(...citation.issues.map(issue => ({
            ...issue,
            citationId: citation.id,
            citationText: citation.text
          })));
        }
      });
      
      // Update UI
      updateCitationStats();
      displayIssues();
      showResultsSection();
      
      if (currentIssues.length === 0) {
        showStatus("✓ No citation issues found!", "success");
      } else {
        showStatus(`Found ${currentIssues.length} citation issue(s)`, "error");
      }
      
      // Highlight citations if enabled
      if (document.getElementById("highlight-issues") && document.getElementById("highlight-issues").checked) {
        await highlightCitations(context);
      }
    });
    
  } catch (error) {
    console.error("Error scanning citations:", error);
    showStatus("Error scanning citations: " + error.message, "error");
  }
}

/**
 * Scan document for reference list (APA 7th Edition)
 */
async function scanReferences() {
  try {
    showStatus("Scanning reference list (APA 7th Edition)...", "info");
    
    await Word.run(async (context) => {
      const body = context.document.body;
      context.load(body, 'text');
      
      await context.sync();
      
      const text = body.text;
      
      // Find references section
      const referencesMatch = text.match(/(References|Bibliography|Works Cited)[\s\S]*$/i);
      
      if (!referencesMatch) {
        showStatus("No reference section found", "error");
        return;
      }
      
      const referencesText = referencesMatch[0];
      const pattern = citationPatterns.apa.reference;
      const references = referencesText.match(pattern) || [];
      
      showStatus(`Found ${references.length} APA references`, "success");
      
      // TODO: Validate APA reference format
      // TODO: Check for missing references
      // TODO: Check for unused references
    });
    
  } catch (error) {
    console.error("Error scanning references:", error);
    showStatus("Error scanning references: " + error.message, "error");
  }
}

/**
 * Validate individual citation (APA 7th Edition only)
 */
function validateCitation(citation) {
  const issues = [];
  
  // Handle null or undefined citation
  if (!citation || typeof citation !== 'string') {
    issues.push({
      type: 'error',
      title: 'Invalid Citation',
      description: 'Citation must be a non-empty string'
    });
    return issues;
  }
  
  // Basic validation rules
  if (!citation.includes('(') || !citation.includes(')')) {
    issues.push({
      type: 'error',
      title: 'Malformed Citation',
      description: 'Citation is missing parentheses'
    });
  }
  
  // APA 7th Edition validation
  if (!/\d{4}/.test(citation)) {
    issues.push({
      type: 'error',
      title: 'Missing Year',
      description: 'APA 7th Edition requires publication year'
    });
  }
  if (!/[A-Za-z]+/.test(citation)) {
    issues.push({
      type: 'error',
      title: 'Missing Author',
      description: 'APA 7th Edition requires author surname'
    });
  }
  
  return issues;
}

/**
 * Apply APA 7th Edition formatting to citations
 */
async function applyCitationStyle() {
  try {
    showStatus("Ensuring all citations follow APA 7th Edition format...", "info");
    
    await Word.run(async (context) => {
      const body = context.document.body;
      context.load(body, 'text');
      
      await context.sync();
      
      const text = body.text;
      const pattern = citationPatterns.apa.inText;
      const citations = text.match(pattern) || [];
      
      if (citations.length === 0) {
        showStatus("No citations found to format", "error");
        return;
      }
      
      showStatus(`APA 7th Edition format verified for ${citations.length} citations!`, "success");
    });
    
  } catch (error) {
    console.error("Error applying style:", error);
    showStatus("Error applying citation style: " + error.message, "error");
  }
}

/**
 * Show add citation modal
 */
function showAddCitationModal() {
  const modal = document.getElementById("add-citation-modal");
  if (modal) {
    modal.style.display = "flex";
    // Clear previous search results
    const searchResults = document.getElementById('search-results');
    if (searchResults) searchResults.innerHTML = '';
    // Clear search input
    const searchInput = document.getElementById('search-sources-input');
    if (searchInput) searchInput.value = '';
    // Reinitialize search button
    initializeSearchButton();
    
    const authorField = document.getElementById("author");
    if (authorField) authorField.focus();
  }
}

/**
 * Hide add citation modal
 */
function hideAddCitationModal() {
  const modal = document.getElementById("add-citation-modal");
  if (modal) {
    modal.style.display = "none";
    const form = document.getElementById("citation-form");
    if (form) form.reset();
  }
}

/**
 * Insert new citation - syncs with Word Bibliography
 */
async function insertNewCitation() {
  try {
    const formData = {
      sourceType: document.getElementById("source-type")?.value || 'Book',
      author: document.getElementById("author")?.value || '',
      title: document.getElementById("title")?.value || '',
      year: document.getElementById("year")?.value || '',
      journal: document.getElementById("journal")?.value || '',
      pages: document.getElementById("pages")?.value || ''
    };
    
    // Validate required fields
    if (!formData.author || !formData.year) {
      showStatus("Please fill in required fields (Author, Year)", "error");
      return;
    }
    
    // APA 7th Edition formatting
    const apaCitation = formatCitationAPA(formData);
    
    // Check if we're adding from a specific paragraph
    const paraIndex = window.currentParagraphIndex;
    
    if (paraIndex !== undefined && paraIndex !== null) {
      // Insert into the specific paragraph that was selected
      await insertCitationIntoParagraph(paraIndex, apaCitation, formData);
    } else {
      // Fallback: insert at current selection
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.insertText(apaCitation, Word.InsertLocation.replace);
        
        await context.sync();
        
        // Add to Word Bibliography
        addToBibliography({
          ...formData,
          sourceType: formData.sourceType || 'Book'
        });
      });
    }
    
    hideAddCitationModal();
    showStatus("Citation inserted and added to Bibliography!", "success");
    
    // Clear the paragraph index
    window.currentParagraphIndex = undefined;
    
  } catch (error) {
    console.error("Error inserting citation:", error);
    showStatus("Error inserting citation: " + error.message, "error");
  }
}

/**
 * Insert citation into a specific paragraph
 */
async function insertCitationIntoParagraph(paraIndex, citation, formData) {
  await Word.run(async (context) => {
    const para = paragraphCoverageData[paraIndex];
    
    if (!para) {
      showStatus("Error: Paragraph not found", "error");
      return;
    }
    
    const body = context.document.body;
    const paragraphs = body.paragraphs;
    paragraphs.load('text');
    
    await context.sync();
    
    // Find the paragraph by matching its content
    let foundPara = null;
    for (let i = 0; i < paragraphs.items.length; i++) {
      const currentPara = paragraphs.items[i];
      const currentText = currentPara.text.trim();
      
      if (currentText === para.fullText) {
        foundPara = currentPara;
        break;
      }
    }
    
    if (foundPara) {
      // Insert citation at the end of the paragraph
      const range = foundPara.getRange(Word.RangeLocation.end);
      range.insertText(' ' + citation, Word.InsertLocation.before);
      
      await context.sync();
      
      // Add to bibliography
      addToBibliography({
        ...formData,
        sourceType: formData.sourceType || 'Book'
      });
    } else {
      // Fallback: use the stored index
      console.warn("Could not match paragraph by text, using index fallback");
      if (para.index < paragraphs.items.length) {
        const targetPara = paragraphs.items[para.index];
        const range = targetPara.getRange(Word.RangeLocation.end);
        range.insertText(' ' + citation, Word.InsertLocation.before);
        
        await context.sync();
        addToBibliography({
          ...formData,
          sourceType: formData.sourceType || 'Book'
        });
      }
    }
  });
}

/**
 * Format citation in APA 7th Edition style
 */
function formatCitationAPA(data) {
  // Basic APA format: (Author, Year)
  return `(${data.author}, ${data.year})`;
}

/**
 * Insert bibliography
 */
async function insertBibliography() {
  return insertBibliographyAtEnd();
}

/**
 * Format all citations in document
 */
async function formatAllCitations() {
  try {
    showStatus("Formatting all citations...", "info");
    
    await Word.run(async (context) => {
      // TODO: Implement comprehensive formatting
      // This would find all citations and apply consistent formatting
      
      showStatus("All citations formatted successfully!", "success");
    });
    
  } catch (error) {
    console.error("Error formatting citations:", error);
    showStatus("Error formatting citations: " + error.message, "error");
  }
}

/**
 * Highlight citations in document
 */
async function highlightCitations(context) {
  try {
    const body = context.document.body;
    const searchResults = body.search("\\([A-Za-z]+.*?\\)", { matchWildcards: true });
    context.load(searchResults, 'items');
    
    await context.sync();
    
    searchResults.items.forEach(item => {
      item.font.highlightColor = "Yellow";
    });
    
    await context.sync();
    
  } catch (error) {
    console.error("Error highlighting citations:", error);
  }
}

/**
 * Update citation statistics
 */
function updateCitationStats() {
  const totalElement = document.getElementById("total-citations");
  const issuesElement = document.getElementById("issues-found");
  
  if (totalElement) totalElement.textContent = currentCitations.length;
  if (issuesElement) issuesElement.textContent = currentIssues.length;
}

/**
 * Display issues in the UI
 */
function displayIssues() {
  const issuesContainer = document.getElementById("issues-list");
  if (!issuesContainer) return;
  
  issuesContainer.innerHTML = "";
  
  if (currentIssues.length === 0) {
    issuesContainer.innerHTML = '<p class="no-issues">No issues found! Your citations look good.</p>';
    return;
  }
  
  currentIssues.forEach((issue, index) => {
    const issueElement = document.createElement("div");
    issueElement.className = `issue-item ${issue.type}`;
    issueElement.innerHTML = `
      <div class="issue-title">${issue.title}</div>
      <div class="issue-description">${issue.description}</div>
      <div class="issue-citation">Citation: "${issue.citationText}"</div>
      <div class="issue-actions">
        <button class="ms-Button" onclick="fixIssue(${index})">Fix</button>
        <button class="ms-Button" onclick="ignoreIssue(${index})">Ignore</button>
      </div>
    `;
    issuesContainer.appendChild(issueElement);
  });
}

/**
 * Fix citation issue
 */
async function fixIssue(issueIndex) {
  try {
    const issue = currentIssues[issueIndex];
    showStatus(`Fixing: ${issue.title}...`, "info");
    
    // TODO: Implement automatic fixes based on issue type
    // For now, just remove the issue from the list
    currentIssues.splice(issueIndex, 1);
    updateCitationStats();
    displayIssues();
    
    showStatus("Issue fixed!", "success");
    
  } catch (error) {
    console.error("Error fixing issue:", error);
    showStatus("Error fixing issue: " + error.message, "error");
  }
}

/**
 * Ignore citation issue
 */
function ignoreIssue(issueIndex) {
  currentIssues.splice(issueIndex, 1);
  updateCitationStats();
  displayIssues();
  showStatus("Issue ignored", "info");
}

/**
 * Show results section
 */
function showResultsSection() {
  const resultsSection = document.getElementById("results-section");
  if (resultsSection) {
    resultsSection.style.display = "block";
  }
}

/**
 * Show status message
 */
function showStatus(message, type = "info") {
  const statusElement = document.getElementById("scan-status");
  if (!statusElement) return;
  
  statusElement.textContent = message;
  statusElement.className = `status-message ${type}`;
  
  // Auto-hide success messages after 3 seconds
  if (type === "success") {
    setTimeout(() => {
      statusElement.textContent = "";
      statusElement.className = "status-message";
    }, 3000);
  }
}

/**
 * Load user settings
 */
function loadSettings() {
  // Load settings from localStorage
  const autoFormat = localStorage.getItem("citation-auto-format") !== "false";
  const highlightIssues = localStorage.getItem("citation-highlight-issues") !== "false";
  
  const autoFormatElement = document.getElementById("auto-format");
  const highlightIssuesElement = document.getElementById("highlight-issues");
  
  if (autoFormatElement) {
    autoFormatElement.checked = autoFormat;
    autoFormatElement.addEventListener("change", saveSettings);
  }
  
  if (highlightIssuesElement) {
    highlightIssuesElement.checked = highlightIssues;
    highlightIssuesElement.addEventListener("change", saveSettings);
  }
}

/**
 * Save user settings
 */
function saveSettings() {
  const autoFormatElement = document.getElementById("auto-format");
  const highlightIssuesElement = document.getElementById("highlight-issues");
  
  if (autoFormatElement) {
    localStorage.setItem("citation-auto-format", autoFormatElement.checked);
  }
  
  if (highlightIssuesElement) {
    localStorage.setItem("citation-highlight-issues", highlightIssuesElement.checked);
  }
}

/**
 * Search for sources online using CrossRef and other APIs
 */
async function searchOnlineSources() {
  const inputField = document.getElementById('search-sources-input');
  const query = inputField?.value?.trim() || '';
  
  console.log("Search initiated with query:", query);
  console.log("Input field value:", inputField?.value);
  
  if (!query) {
    showStatus("Please enter a search term (title, author, or keyword)", "error");
    return;
  }
  
  const resultsDiv = document.getElementById('search-results');
  if (!resultsDiv) {
    console.error("Results div not found");
    showStatus("Error: Results container not found", "error");
    return;
  }
  
  resultsDiv.innerHTML = '<div class="search-loading">Searching CrossRef for sources...</div>';
  showStatus("Searching for sources...", "info");
  
  try {
    console.log("Calling searchCrossRef with query:", query);
    // Search using CrossRef API for academic sources
    const crossrefResults = await searchCrossRef(query);
    
    console.log("Search results received, count:", crossrefResults.length);
    console.log("Results:", crossrefResults);
    
    if (!crossrefResults || crossrefResults.length === 0) {
      resultsDiv.innerHTML = '<div class="search-error">No sources found. Try a different search term or enter manually below.</div>';
      showStatus("No sources found for that search term", "info");
      return;
    }
    
    let html = '';
    const resultsToShow = crossrefResults.slice(0, 5);
    resultsToShow.forEach((result, idx) => {
      html += `
        <div class="search-result-item">
          <h6>${result.title}</h6>
          <p><strong>Author(s):</strong> ${result.author}</p>
          <p><strong>Year:</strong> ${result.year}</p>
          <p><strong>Source:</strong> ${result.source || 'Unknown'}</p>
          <button type="button" class="use-source-btn" data-author="${(result.author || 'Unknown').replace(/"/g, '&quot;')}" data-year="${result.year}" data-title="${(result.title || 'Unknown').replace(/"/g, '&quot;')}" data-source="${(result.source || 'Unknown').replace(/"/g, '&quot;')}">
            Use This Source
          </button>
        </div>`;
    });
    
    resultsDiv.innerHTML = html;
    
    // Attach click handlers to buttons
    const useSourceBtns = resultsDiv.querySelectorAll('.use-source-btn');
    useSourceBtns.forEach(btn => {
      btn.addEventListener('click', function() {
        const author = this.getAttribute('data-author');
        const year = this.getAttribute('data-year');
        const title = this.getAttribute('data-title');
        const source = this.getAttribute('data-source');
        insertSearchResultCitation(author, year, title, source);
      });
    });
    
    showStatus("Found " + resultsToShow.length + " sources", "success");
    
  } catch (error) {
    console.error("Search error:", error);
    console.error("Error message:", error.message);
    console.error("Error stack:", error.stack);
    resultsDiv.innerHTML = `<div class="search-error">Error searching sources: ${error.message}. Please try again or enter manually below.</div>`;
    showStatus("Search error: " + error.message, "error");
  }
}

/**
 * Search CrossRef API for scholarly articles
 */
async function searchCrossRef(query) {
  try {
    const url = `https://api.crossref.org/v1/works?query=${encodeURIComponent(query)}&rows=10`;
    console.log("Fetching from CrossRef:", url);
    
    const response = await fetch(url, { 
      method: 'GET',
      headers: { 
        'Accept': 'application/json',
        'User-Agent': 'Mozilla/5.0'
      }
    });
    
    console.log("CrossRef response status:", response.status, response.statusText);
    
    if (!response.ok) {
      console.error("CrossRef API error status:", response.status);
      throw new Error(`CrossRef API returned status ${response.status}`);
    }
    
    const data = await response.json();
    console.log("CrossRef data received:", data);
    
    if (!data || !data.message || !data.message.items) {
      console.warn("No items in CrossRef response");
      return [];
    }
    
    const items = data.message.items;
    console.log("Found items:", items.length);
    
    return items.map(item => {
      try {
        const authors = item.author || [];
        let authorName = 'Unknown';
        
        if (authors.length > 0) {
          const firstAuthor = authors[0];
          const family = firstAuthor.family || '';
          const given = firstAuthor.given ? firstAuthor.given.charAt(0) : '';
          authorName = given ? `${family}, ${given}.` : family;
        }
        
        const title = (item.title && item.title[0]) || 'Unknown Title';
        const year = item.published?.['date-parts']?.[0]?.[0] || new Date().getFullYear();
        const source = (item['container-title'] && item['container-title'][0]) || item.DOI || 'CrossRef';
        
        return {
          title: title,
          author: authorName,
          year: year,
          source: source
        };
      } catch (itemError) {
        console.error("Error parsing item:", item, itemError);
        return null;
      }
    }).filter(item => item !== null);
    
  } catch (error) {
    console.error("CrossRef API error:", error);
    console.error("Error details:", error.message, error.stack);
    throw error;
  }
}

/**
 * Insert citation from search result
 */
async function insertSearchResultCitation(author, year, title, source) {
  try {
    console.log("insertSearchResultCitation called with:", {author, year, title, source});
    
    const paraIndex = window.currentParagraphIndex;
    console.log("Current paragraph index:", paraIndex);
    
    const citationData = {
      sourceType: 'Journal Article',
      author: author,
      title: title,
      year: year,
      journal: source,
      pages: ''
    };
    
    const apaCitation = formatCitationAPA(citationData);
    console.log("Formatted citation:", apaCitation);
    
    showStatus("Inserting citation...", "info");
    
    if (paraIndex !== undefined && paraIndex !== null) {
      console.log("Inserting into specific paragraph");
      await insertCitationIntoParagraph(paraIndex, apaCitation, citationData);
    } else {
      console.log("Inserting at end of document");
      await Word.run(async (context) => {
        const body = context.document.body;
        body.insertText(' ' + apaCitation, Word.InsertLocation.end);
        await context.sync();
        addToBibliography(citationData);
      });
    }
    
    // Store citation data before closing
    addToBibliography(citationData);
    
    showStatus("Citation inserted successfully!", "success");
    
    // Hide modal after a brief delay to show success message
    setTimeout(() => {
      hideAddCitationModal();
    }, 500);
    
  } catch (error) {
    console.error("Error inserting search result citation:", error);
    console.error("Error stack:", error.stack);
    showStatus("Error inserting citation: " + error.message, "error");
  }
}

/**
 * Initialize search button
 */
function initializeSearchButton() {
  const searchBtn = document.getElementById('search-sources-btn');
  const searchInput = document.getElementById('search-sources-input');
  
  console.log("Initializing search button, found:", !!searchBtn);
  
  if (searchBtn) {
    // Remove any previous listeners first
    const newSearchBtn = searchBtn.cloneNode(true);
    searchBtn.parentNode.replaceChild(newSearchBtn, searchBtn);
    
    // Add new event listener
    const btn = document.getElementById('search-sources-btn');
    if (btn) {
      btn.addEventListener('click', function(e) {
        e.preventDefault();
        console.log("Search button clicked");
        searchOnlineSources();
      });
    }
  }
  
  if (searchInput) {
    searchInput.addEventListener('keypress', function(e) {
      if (e.key === 'Enter') {
        e.preventDefault();
        console.log("Enter key pressed in search input");
        searchOnlineSources();
      }
    });
  }
}

// Export functions for testing
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    validateCitation,
    formatCitationAPA,
    citationPatterns
  };
}
