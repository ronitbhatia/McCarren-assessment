/**
 * UI Controller for managing the task pane interface
 * Handles button interactions, loading states, and user feedback
 */

import { executeRedactionWorkflow, WorkflowResult } from '../services/workflow-service';

export class UIController {
  private button: HTMLButtonElement | null = null;
  private statusElement: HTMLElement | null = null;
  private loadingElement: HTMLElement | null = null;

  constructor() {
    // Delay initialization to ensure DOM is ready
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', () => {
        this.initializeElements();
        this.attachEventListeners();
      });
    } else {
      // Use setTimeout to ensure DOM is fully ready
      setTimeout(() => {
        this.initializeElements();
        this.attachEventListeners();
      }, 100);
    }
  }

  private initializeElements(): void {
    console.log('Initializing UI elements...');
    this.button = document.getElementById('redact-button') as HTMLButtonElement;
    this.statusElement = document.getElementById('status-message');
    this.loadingElement = document.getElementById('loading-indicator');
    
    console.log('Button found:', !!this.button);
    console.log('Status element found:', !!this.statusElement);
    console.log('Loading element found:', !!this.loadingElement);
    
    if (!this.button) {
      console.error('Redact button not found in DOM');
      console.error('Available elements:', Array.from(document.querySelectorAll('*')).map(el => el.id || el.tagName));
    }
    if (!this.statusElement) {
      console.error('Status message element not found in DOM');
    }
  }

  private attachEventListeners(): void {
    if (this.button) {
      // Remove any existing listeners first
      const newButton = this.button.cloneNode(true);
      this.button.parentNode?.replaceChild(newButton, this.button);
      this.button = newButton as HTMLButtonElement;
      
      this.button.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
        console.log('Button clicked! Event:', e);
        this.handleRedactClick().catch(err => {
          console.error('Unhandled error in handleRedactClick:', err);
        });
      });
      console.log('Button event listener attached successfully');
      
      // Test if button is clickable
      this.button.style.cursor = 'pointer';
    } else {
      console.error('Cannot attach event listener: button not found');
      // Try again after a delay
      setTimeout(() => {
        this.initializeElements();
        this.attachEventListeners();
      }, 500);
    }
  }

  async handleRedactClick(): Promise<void> {
    console.log('handleRedactClick called');
    console.log('Button:', this.button);
    console.log('Status element:', this.statusElement);
    
    if (!this.button || !this.statusElement) {
      console.error('UI elements not found in handleRedactClick');
      alert('UI elements not found. Please refresh the task pane.');
      return;
    }

    console.log('Redact button clicked - starting workflow');
    this.setLoading(true);
    this.setStatus('Processing document...', 'info');

    try {
      // First, test if Word API is available
      if (typeof Word === 'undefined') {
        throw new Error('Word API is not available. Make sure you are in Microsoft Word.');
      }
      
      console.log('Word API available, starting redaction workflow...');
      const result = await executeRedactionWorkflow();
      console.log('Workflow completed:', JSON.stringify(result, null, 2));
      this.handleWorkflowResult(result);
    } catch (error) {
      console.error('Error in handleRedactClick:', error);
      const errorMessage = error instanceof Error ? error.message : String(error);
      console.error('Error details:', {
        message: errorMessage,
        stack: error instanceof Error ? error.stack : 'No stack trace',
        name: error instanceof Error ? error.name : 'Unknown'
      });
      this.setStatus(
        `Error: ${errorMessage}`,
        'error'
      );
    } finally {
      this.setLoading(false);
    }
  }

  private handleWorkflowResult(result: WorkflowResult): void {
    if (!this.statusElement) return;

    if (result.success) {
      const messages: string[] = [];
      
      if (result.trackChangesEnabled) {
        messages.push('Track Changes enabled');
      } else {
        messages.push('Track Changes not available in this Word version');
      }
      
      messages.push('Confidential header inserted');
      messages.push(`${result.redactedCount} item(s) redacted`);

      this.setStatus(messages.join(' • '), 'success');
    } else {
      this.setStatus(
        result.error || 'Redaction failed. Please try again.',
        'error'
      );
    }
  }

  private setLoading(loading: boolean): void {
    if (this.button) {
      this.button.disabled = loading;
      this.button.textContent = loading ? 'Processing...' : 'Redact Document';
    }

    if (this.loadingElement) {
      this.loadingElement.style.display = loading ? 'block' : 'none';
    }
  }

  private setStatus(message: string, type: 'info' | 'success' | 'error'): void {
    if (!this.statusElement) return;

    this.statusElement.textContent = message;
    this.statusElement.className = `status-message status-${type}`;
  }
}

