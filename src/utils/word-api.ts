/**
 * Utility functions for Word API initialization and requirement set detection
 */

/**
 * Checks if Word API requirement set 1.5 is available
 * Requirement set 1.5 includes Track Changes support
 * Must be called after Office.js is initialized
 */
export function isRequirementSet15Supported(): boolean {
  try {
    if (!Office || !Office.context || !Office.context.requirements) {
      return false;
    }
    return (
      Office.context.requirements.isSetSupported('WordApi', '1.5') ||
      Office.context.requirements.isSetSupported('WordApi', '1.6') ||
      Office.context.requirements.isSetSupported('WordApi', '1.7') ||
      Office.context.requirements.isSetSupported('WordApi', '1.8')
    );
  } catch (error) {
    console.warn('Error checking requirement set:', error);
    return false;
  }
}

/**
 * Initializes Office.js and returns a promise that resolves when ready
 */
export function initializeOffice(): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.onReady((info) => {
      if (info.host === Office.HostType.Word) {
        resolve();
      } else {
        reject(new Error('This add-in only works in Microsoft Word'));
      }
    });
  });
}

