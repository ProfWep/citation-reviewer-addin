/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global Office, Word */

Office.onReady(() => {
  // Office is ready
});

/**
 * Quick scan function called from ribbon button
 * @param event
 */
function quickScan(event) {
  Word.run(async (context) => {
    try {
      const body = context.document.body;
      context.load(body, 'text');
      
      await context.sync();
      
      const text = body.text;
      
      // Quick citation pattern matching (APA style)
      const citationPattern = /\([A-Za-z]+(?:,\s*[A-Za-z]+)*,?\s*\d{4}[a-z]?(?:,\s*p{1,2}\.\s*\d+(?:-\d+)?)?\)/g;
      const citations = text.match(citationPattern) || [];
      
      // Basic validation
      let issues = 0;
      citations.forEach(citation => {
        // Check for common issues
        if (!citation.includes(',')) issues++; // Missing comma
        if (!/\d{4}/.test(citation)) issues++; // Missing year
        if (citation.includes('  ')) issues++; // Double spaces
      });
      
      // Show notification
      let message;
      if (citations.length === 0) {
        message = "No citations found in document";
      } else if (issues === 0) {
        message = `✓ Found ${citations.length} citation(s) - No issues detected`;
      } else {
        message = `Found ${citations.length} citation(s) with ${issues} potential issue(s)`;
      }
      
      // Use Office notification
      Office.addin.showAsTaskpane();
      
      // Store results for taskpane
      sessionStorage.setItem('quickScanResults', JSON.stringify({
        totalCitations: citations.length,
        issues: issues,
        message: message
      }));
      
    } catch (error) {
      console.error("Quick scan error:", error);
    }
    
    event.completed();
  });
}

/**
 * Show citation statistics notification
 */
function showCitationStats(totalCitations, issues) {
  const notification = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: `Citations: ${totalCitations}, Issues: ${issues}`,
    icon: "icon1",
    persistent: false
  };
  
  // Note: This is for Outlook, Word uses different notification methods
  // In Word, we'll rely on the taskpane for feedback
}

/**
 * Highlight all citations in document
 */
async function highlightAllCitations(context) {
  try {
    const body = context.document.body;
    
    // Search for citation patterns
    const searchResults = body.search("\\([A-Za-z]+.*?\\)", { 
      matchWildcards: true 
    });
    
    context.load(searchResults, 'items');
    await context.sync();
    
    // Highlight found citations
    searchResults.items.forEach(item => {
      item.font.highlightColor = "Yellow";
    });
    
    await context.sync();
    
  } catch (error) {
    console.error("Error highlighting citations:", error);
  }
}

/**
 * Quick format function for immediate citation cleanup
 */
function quickFormat(event) {
  Word.run(async (context) => {
    try {
      const body = context.document.body;
      context.load(body, 'text');
      
      await context.sync();
      
      let text = body.text;
      let changesCount = 0;
      
      // Quick formatting fixes
      
      // Fix double spaces in citations
      const doubleSpacePattern = /(\([^)]*)\s{2,}([^)]*\))/g;
      const originalText = text;
      text = text.replace(doubleSpacePattern, '$1 $2');
      if (text !== originalText) changesCount++;
      
      // Fix missing spaces after commas in citations
      const missingSpacePattern = /(\([^)]*),([A-Za-z])/g;
      text = text.replace(missingSpacePattern, '$1, $2');
      
      // Fix spacing around years
      const yearSpacePattern = /(\([^)]*),\s*(\d{4})/g;
      text = text.replace(yearSpacePattern, '$1, $2');
      
      // Apply changes if any were made
      if (text !== body.text) {
        body.clear();
        body.insertText(text, Word.InsertLocation.start);
        await context.sync();
        changesCount++;
      }
      
      // Store results
      sessionStorage.setItem('quickFormatResults', JSON.stringify({
        changesCount: changesCount,
        message: changesCount > 0 ? 
          `Applied ${changesCount} formatting fix(es)` : 
          'No formatting issues found'
      }));
      
    } catch (error) {
      console.error("Quick format error:", error);
    }
    
    event.completed();
  });
}

/**
 * Insert citation template at cursor
 */
function insertCitationTemplate(event) {
  Word.run(async (context) => {
    try {
      const selection = context.document.getSelection();
      
      // Insert basic citation template
      const template = "(Author, Year)";
      selection.insertText(template, Word.InsertLocation.replace);
      
      // Select the template text for easy editing
      const range = selection.getRange();
      range.select();
      
      await context.sync();
      
    } catch (error) {
      console.error("Insert template error:", error);
    }
    
    event.completed();
  });
}

/**
 * Validate document citations
 */
function validateCitations(event) {
  Word.run(async (context) => {
    try {
      const body = context.document.body;
      context.load(body, 'text');
      
      await context.sync();
      
      const text = body.text;
      const issues = [];
      
      // Find all potential citations
      const citationPattern = /\([^)]*\)/g;
      const matches = text.match(citationPattern) || [];
      
      matches.forEach((match, index) => {
        // Validate each citation
        if (!match.includes(',') && /\d{4}/.test(match)) {
          issues.push(`Citation ${index + 1}: Missing comma before year`);
        }
        
        if (!/\d{4}/.test(match) && /[A-Za-z]/.test(match)) {
          issues.push(`Citation ${index + 1}: Missing publication year`);
        }
        
        if (match.includes('  ')) {
          issues.push(`Citation ${index + 1}: Contains double spaces`);
        }
        
        if (match.length < 6) {
          issues.push(`Citation ${index + 1}: Appears incomplete`);
        }
      });
      
      // Store validation results
      sessionStorage.setItem('validationResults', JSON.stringify({
        totalCitations: matches.length,
        issues: issues,
        message: issues.length === 0 ? 
          'All citations appear valid' : 
          `Found ${issues.length} issue(s) in citations`
      }));
      
      // Open taskpane to show results
      Office.addin.showAsTaskpane();
      
    } catch (error) {
      console.error("Validation error:", error);
    }
    
    event.completed();
  });
}

// Register functions for ribbon commands
Office.actions.associate("quickScan", quickScan);
Office.actions.associate("quickFormat", quickFormat);
Office.actions.associate("insertCitationTemplate", insertCitationTemplate);
Office.actions.associate("validateCitations", validateCitations);
