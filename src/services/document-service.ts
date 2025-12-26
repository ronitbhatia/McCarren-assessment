/**
 * Document service for Word document operations
 * Handles Track Changes, header insertion, and document content retrieval
 */

import { isRequirementSet15Supported } from '../utils/word-api';

/**
 * Enables Track Changes in the document if supported
 */
export async function enableTrackChanges(): Promise<boolean> {
  try {
    console.log('Checking if Track Changes is supported...');
    if (!isRequirementSet15Supported()) {
      console.warn('Track Changes is not supported in this Word version');
      return false;
    }

    console.log('Enabling Track Changes...');
    await Word.run(async (context) => {
      const document = context.document;
      // Type assertion needed because trackRevisions is part of requirement set 1.5
      (document as any).trackRevisions = true;
      await context.sync();
    });

    console.log('Track Changes enabled successfully');
    return true;
  } catch (error) {
    console.error('Error enabling Track Changes:', error);
    return false;
  }
}

/**
 * Inserts a confidential header at the top of the document
 * The insertion will be tracked if Track Changes is enabled
 */
export async function insertConfidentialHeader(): Promise<void> {
  console.log('Inserting confidential header...');
  try {
    await Word.run(async (context) => {
      const document = context.document;
      const headerText = 'CONFIDENTIAL DOCUMENT';

      const body = document.body;
      
      // Insert header at the very beginning of the document
      const headerParagraph = body.insertParagraph(headerText, Word.InsertLocation.start);
      
      // Format the header paragraph
      headerParagraph.font.bold = true;
      headerParagraph.font.size = 16;
      headerParagraph.alignment = Word.Alignment.centered;
      
      // Insert a newline after the header for spacing
      body.insertParagraph('', Word.InsertLocation.start);
      
      await context.sync();
      console.log('Header inserted successfully');
    });
  } catch (error) {
    console.error('Error inserting header:', error);
    throw error;
  }
}

/**
 * Retrieves the complete textual content of the document
 */
export async function getDocumentContent(): Promise<string> {
  let content = '';

  await Word.run(async (context) => {
    const document = context.document;
    const body = document.body;
    body.load('text');
    await context.sync();
    content = body.text;
  });

  return content;
}

