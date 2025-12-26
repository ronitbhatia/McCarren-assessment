/**
 * Main entry point for the Office Add-in task pane
 * Initializes Office.js and sets up the UI
 */

import { initializeOffice } from './utils/word-api';
import { UIController } from './ui/ui-controller';

/**
 * Initialize the add-in when Office.js is ready
 */
async function initialize(): Promise<void> {
  console.log('Initializing add-in...');
  try {
    // Wait for Office.js to be available
    if (typeof Office === 'undefined') {
      console.log('Waiting for Office.js to load...');
      // Wait a bit and retry if Office.js hasn't loaded yet
      await new Promise((resolve) => setTimeout(resolve, 100));
      if (typeof Office === 'undefined') {
        throw new Error('Office.js failed to load. Please refresh the page.');
      }
    }

    console.log('Office.js loaded, initializing Office...');
    await initializeOffice();
    console.log('Office initialized successfully');
    
    // Initialize UI controller
    console.log('Initializing UI controller...');
    const uiController = new UIController();
    // Store in window for debugging and as fallback
    (window as any).uiController = uiController;
    (window as any).handleRedactClick = async () => {
      console.log('Fallback handler called from onclick');
      try {
        await uiController.handleRedactClick();
      } catch (error) {
        console.error('Error in fallback handler:', error);
      }
    };
    console.log('UI controller initialized and stored in window.uiController');
    console.log('Fallback handler available at window.handleRedactClick');
    
    // Show initial status
    const statusElement = document.getElementById('status-message');
    if (statusElement) {
      statusElement.style.display = 'flex';
      statusElement.textContent = 'Ready to redact document. Click the button to start.';
      statusElement.className = 'status-message status-info';
    } else {
      console.warn('Status element not found');
    }
    
    // Test button click programmatically
    setTimeout(() => {
      const testButton = document.getElementById('redact-button');
      if (testButton) {
        console.log('Test: Button found, can be clicked:', !(testButton as HTMLButtonElement).disabled);
        // Add a test click handler to verify button works
        testButton.addEventListener('click', () => {
          console.log('TEST: Button click detected directly!');
        }, { once: true });
      } else {
        console.error('TEST: Button not found after initialization');
      }
    }, 500);
    
    console.log('Add-in initialization complete');
  } catch (error) {
    console.error('Initialization error:', error);
    const statusElement = document.getElementById('status-message');
    if (statusElement) {
      statusElement.style.display = 'flex';
      statusElement.textContent = `Error: ${error instanceof Error ? error.message : 'Failed to initialize'}`;
      statusElement.className = 'status-message status-error';
    }
  }
}

// Wait for Office.js script to load before initializing
function waitForOfficeJs(): void {
  // Ensure DOM is ready
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => {
      checkOfficeAndInitialize();
    });
  } else {
    checkOfficeAndInitialize();
  }
}

function checkOfficeAndInitialize(): void {
  if (typeof Office !== 'undefined' && Office.onReady) {
    initialize();
  } else {
    // Check if script is still loading
    let attempts = 0;
    const maxAttempts = 10;
    const checkInterval = setInterval(() => {
      attempts++;
      if (typeof Office !== 'undefined' && Office.onReady) {
        clearInterval(checkInterval);
        initialize();
      } else if (attempts >= maxAttempts) {
        clearInterval(checkInterval);
        // Office.js failed to load
        const statusElement = document.getElementById('status-message');
        if (statusElement) {
          statusElement.style.display = 'flex';
          statusElement.textContent = 'Error: Office.js failed to load. Please refresh the page.';
          statusElement.className = 'status-message status-error';
        }
        console.error('Office.js failed to load after', maxAttempts, 'attempts');
      }
    }, 200);
  }
}

// Start initialization
waitForOfficeJs();

