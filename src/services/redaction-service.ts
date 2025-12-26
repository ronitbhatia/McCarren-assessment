/**
 * Redaction service for identifying and redacting sensitive information
 * Handles emails, phone numbers, and Social Security Numbers
 */

/**
 * Pattern definitions for sensitive information
 */
const PATTERNS = {
  email: /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b/g,
  phone: /(\+?1[-.\s]?)?\(?([0-9]{3})\)?[-.\s]?([0-9]{3})[-.\s]?([0-9]{4})\b/g,
  ssn: /\b\d{3}-\d{2}-\d{4}\b/g,
} as const;

/**
 * Redaction markers
 */
const REDACTION_MARKERS = {
  email: '[REDACTED EMAIL]',
  phone: '[REDACTED PHONE]',
  ssn: '[REDACTED SSN]',
} as const;

/**
 * Interface for redaction match information
 */
interface RedactionMatch {
  type: 'email' | 'phone' | 'ssn';
  text: string;
  marker: string;
}

/**
 * Finds all sensitive information in text
 */
export function findSensitiveInformation(text: string): RedactionMatch[] {
  const matches: RedactionMatch[] = [];

  // Find emails
  const emailMatches = text.matchAll(PATTERNS.email);
  for (const match of emailMatches) {
    matches.push({
      type: 'email',
      text: match[0],
      marker: REDACTION_MARKERS.email,
    });
  }

  // Find phone numbers
  const phoneMatches = text.matchAll(PATTERNS.phone);
  for (const match of phoneMatches) {
    matches.push({
      type: 'phone',
      text: match[0],
      marker: REDACTION_MARKERS.phone,
    });
  }

  // Find SSNs
  const ssnMatches = text.matchAll(PATTERNS.ssn);
  for (const match of ssnMatches) {
    matches.push({
      type: 'ssn',
      text: match[0],
      marker: REDACTION_MARKERS.ssn,
    });
  }

  return matches;
}

/**
 * Redacts sensitive information from the Word document
 * Uses Word's search API to find and replace text properly
 * Processes matches in reverse order to maintain correct positions
 */
export async function redactDocument(): Promise<{ redacted: number }> {
  let redactedCount = 0;
  console.log('Starting document redaction...');

  try {
    await Word.run(async (context) => {
      const document = context.document;
      const body = document.body;

      // Get document content to find matches
      body.load('text');
      await context.sync();
      const content = body.text;

      // Find all sensitive information
      console.log(`Document content length: ${content.length} characters`);
      const matches = findSensitiveInformation(content);
      console.log(`Found ${matches.length} potential matches`);

      if (matches.length === 0) {
        console.log('No sensitive information found to redact');
        return;
      }

    // Group matches by type and text to process efficiently
    const matchMap = new Map<string, RedactionMatch>();
    for (const match of matches) {
      const key = `${match.type}:${match.text}`;
      if (!matchMap.has(key)) {
        matchMap.set(key, match);
      }
    }

    // Process each unique match
    for (const match of matchMap.values()) {
      try {
        // Escape special regex characters in the search text
        const searchText = match.text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        
        const searchResults = body.search(searchText, {
          matchCase: false,
          matchWholeWord: false,
        });

        context.load(searchResults, 'items');
        await context.sync();

        // Replace each occurrence (process in reverse to maintain positions)
        if (searchResults.items.length > 0) {
          console.log(`Found ${searchResults.items.length} occurrences of ${match.type}: ${match.text}`);
          for (let i = searchResults.items.length - 1; i >= 0; i--) {
            const range = searchResults.items[i];
            range.insertText(match.marker, Word.InsertLocation.replace);
            redactedCount++;
          }
          await context.sync();
          console.log(`Redacted ${searchResults.items.length} occurrence(s) of ${match.type}`);
        }
      } catch (error) {
        console.error(`Error redacting ${match.type} (${match.text}):`, error);
        // Continue with other matches even if one fails
      }
    }
    });
  } catch (error) {
    console.error('Error in redactDocument:', error);
    throw error;
  }

  console.log(`Redaction complete. Total items redacted: ${redactedCount}`);
  return { redacted: redactedCount };
}

