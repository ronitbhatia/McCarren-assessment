# Document Redaction Add-in

A Microsoft Word Office Add-in that automatically redacts sensitive information (emails, phone numbers, Social Security Numbers) from documents, adds a confidentiality header, and enables Track Changes to log all modifications.

## Features

- **Automatic Redaction**: Identifies and redacts emails, phone numbers, and SSNs
- **Confidentiality Header**: Inserts "CONFIDENTIAL DOCUMENT" header at the top of documents
- **Track Changes Integration**: Enables Word's Track Changes feature (when supported) to log all modifications
- **Clean UI**: Modern, responsive task pane interface built with custom CSS
- **Error Handling**: Graceful handling of unsupported Word versions and errors

## Project Structure

```
office-challenge/
├── src/
│   ├── services/          # Business logic modules
│   │   ├── document-service.ts    # Document operations (Track Changes, headers)
│   │   ├── redaction-service.ts   # Redaction engine
│   │   └── workflow-service.ts   # Workflow orchestration
│   ├── ui/                # UI components
│   │   └── ui-controller.ts      # UI event handling and state management
│   ├── utils/             # Utility functions
│   │   └── word-api.ts           # Word API initialization and detection
│   ├── taskpane.ts        # Main entry point
│   └── styles.css         # Custom CSS styles
├── index.html             # Task pane HTML
├── manifest.xml           # Office Add-in manifest
├── vite.config.ts         # Vite build configuration
├── tsconfig.json          # TypeScript configuration
└── package.json           # Dependencies and scripts
```

## Prerequisites

- Node.js (v16 or higher)
- npm or yarn
- Microsoft Word (desktop or web)
- Office Add-in development certificates (installed automatically)

## Installation

1. Clone or download this repository
2. Install dependencies:
   ```bash
   npm install
   ```

## Running the Add-in

1. Start the development server:
   ```bash
   npm start
   ```
   
   This command will:
   - Start the Vite dev server on `https://localhost:3000`
   - Attempt to sideload the add-in to Word automatically

2. If automatic sideloading fails:
   - Open Microsoft Word
   - Go to **Insert** > **Add-ins** > **My Add-ins**
   - Select **Upload My Add-in**
   - Choose `manifest.xml` from this project directory

3. Once loaded:
   - Go to the **Home** tab in Word
   - Click the **"Show Redaction Panel"** button in the ribbon
   - The task pane will open on the right side

## Usage

1. Open a Word document containing sensitive information
2. Click the **"Redact Document"** button in the task pane
3. The add-in will:
   - Enable Track Changes (if supported by your Word version)
   - Insert a "CONFIDENTIAL DOCUMENT" header at the top
   - Redact all emails, phone numbers, and SSNs
4. Review the status message for results
5. Check the document to see redacted content and tracked changes

## Testing

Use the provided `Document-To-Be-Redacted.docx` file to test the add-in. The document contains various instances of sensitive information that should be redacted.

**Note**: The solution is designed to work with any Word document, not just the test document. The redaction logic uses robust pattern matching to identify sensitive information.

## Build for Production

To build the add-in for production:

```bash
npm run build
```

The compiled files will be in the `dist/` directory. Serve these files over HTTPS to use the add-in.

## Technical Details

### Word API Requirement Sets

- **Requirement Set 1.5+**: Required for Track Changes support
- **Requirement Set 1.1+**: Required for basic document operations

The add-in gracefully handles environments where Track Changes is not supported.

### Redaction Patterns

- **Emails**: Standard email format (user@domain.com)
- **Phone Numbers**: Multiple formats including:
  - (123) 456-7890
  - 123-456-7890
  - 123.456.7890
  - +1 123-456-7890
- **SSNs**: Format XXX-XX-XXXX

### Architecture

The codebase follows a clean architecture pattern:
- **Services**: Business logic separated by concern
- **UI**: Presentation layer isolated from business logic
- **Utils**: Reusable utility functions
- **Type Safety**: Full TypeScript with strict mode enabled

## Troubleshooting

### Add-in doesn't load
- Ensure you're using HTTPS (required for Office Add-ins)
- Check that the dev server is running on port 3000
- Verify the manifest.xml is valid: `npm run validate`

### Track Changes not working
- Track Changes requires Word API requirement set 1.5+
- Check Word version compatibility
- The add-in will continue without Track Changes if not supported

### Redaction not finding items
- Ensure the document contains text (not just images)
- Check that patterns match common formats
- Review the status message for redaction count

## Development

### File Structure Guidelines

- **Services**: Pure business logic, no UI dependencies
- **UI**: Handles user interactions and displays feedback
- **Utils**: Shared utilities used across modules
- **Styles**: All CSS in `styles.css`, no inline styles

### Code Quality

- TypeScript strict mode enabled
- Clear separation of concerns
- Comprehensive error handling
- Readable, maintainable code structure

## License

This project is part of a coding challenge submission.

## Support

For issues or questions, please contact the challenge administrators.
