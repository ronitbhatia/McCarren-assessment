/**
 * Workflow service that orchestrates the complete redaction process
 * Executes: Track Changes -> Header Insertion -> Redaction
 */

import { enableTrackChanges, insertConfidentialHeader } from './document-service';
import { redactDocument } from './redaction-service';

export interface WorkflowResult {
  success: boolean;
  trackChangesEnabled: boolean;
  headerInserted: boolean;
  redactedCount: number;
  error?: string;
}

/**
 * Executes the complete redaction workflow
 */
export async function executeRedactionWorkflow(): Promise<WorkflowResult> {
  const result: WorkflowResult = {
    success: false,
    trackChangesEnabled: false,
    headerInserted: false,
    redactedCount: 0,
  };

  try {
    // Verify Word API is available
    if (typeof Word === 'undefined') {
      throw new Error('Word API is not available');
    }

    console.log('Step 1: Enabling Track Changes...');
    // Step 1: Enable Track Changes (if supported)
    try {
      result.trackChangesEnabled = await enableTrackChanges();
      console.log(`Track Changes enabled: ${result.trackChangesEnabled}`);
    } catch (error) {
      console.warn('Track Changes failed, continuing anyway:', error);
      result.trackChangesEnabled = false;
    }

    console.log('Step 2: Inserting confidential header...');
    // Step 2: Insert confidential header
    try {
      await insertConfidentialHeader();
      result.headerInserted = true;
      console.log('Header inserted successfully');
    } catch (error) {
      console.error('Header insertion failed:', error);
      throw new Error(`Failed to insert header: ${error instanceof Error ? error.message : String(error)}`);
    }

    console.log('Step 3: Performing redaction...');
    // Step 3: Perform redaction
    try {
      const redactionResult = await redactDocument();
      result.redactedCount = redactionResult.redacted;
      console.log(`Redaction complete: ${result.redactedCount} items redacted`);
    } catch (error) {
      console.error('Redaction failed:', error);
      throw new Error(`Failed to redact document: ${error instanceof Error ? error.message : String(error)}`);
    }

    result.success = true;
    console.log('Workflow completed successfully');
  } catch (error) {
    result.error = error instanceof Error ? error.message : 'Unknown error occurred';
    console.error('Workflow error:', error);
    console.error('Error stack:', error instanceof Error ? error.stack : 'No stack trace');
    console.error('Error name:', error instanceof Error ? error.name : 'Unknown');
  }

  return result;
}

