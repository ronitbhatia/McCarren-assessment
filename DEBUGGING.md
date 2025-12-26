# Debugging Guide - Add-in Not Working

## How to Check What's Happening

### Step 1: Open Browser Developer Tools

1. **In Word Desktop:**
   - Right-click on the task pane
   - Select **"Inspect"** or **"Inspect Element"**
   - This opens the browser developer tools

2. **In Word Online:**
   - Press `F12` or right-click → **Inspect**
   - Go to the **Console** tab

### Step 2: Check the Console

Look for these log messages in order:

1. ✅ `"Initializing add-in..."` - Add-in started loading
2. ✅ `"Office.js loaded, initializing Office..."` - Office.js is available
3. ✅ `"Office initialized successfully"` - Office is ready
4. ✅ `"UI controller initialized"` - UI is set up
5. ✅ `"Add-in initialization complete"` - Everything loaded

### Step 3: Test the Button

When you click **"Redact Document"**, you should see:

1. ✅ `"Redact button clicked"`
2. ✅ `"Starting redaction workflow..."`
3. ✅ `"Step 1: Enabling Track Changes..."`
4. ✅ `"Step 2: Inserting confidential header..."`
5. ✅ `"Step 3: Performing redaction..."`
6. ✅ `"Workflow completed successfully"`

## Common Issues and Solutions

### Issue 1: "Office.js failed to load"

**Symptoms:**
- Console shows: `"Error: Office.js failed to load"`
- Status message shows error

**Solution:**
1. Refresh the task pane (close and reopen it)
2. Make sure you're running `npm start`
3. Check that the server is running on `https://localhost:3000`

### Issue 2: Button Click Does Nothing

**Symptoms:**
- No console logs when clicking button
- Button doesn't change to "Processing..."

**Possible Causes:**
1. **UI Controller not initialized**
   - Check console for: `"UI controller initialized"`
   - If missing, check for initialization errors

2. **Button element not found**
   - Check console for: `"UI elements not found"`
   - Verify HTML has `id="redact-button"`

**Solution:**
- Refresh the task pane
- Check browser console for errors

### Issue 3: Workflow Starts But Fails

**Symptoms:**
- Button shows "Processing..." but then stops
- Error message appears in status

**Check Console For:**
- `"Workflow error:"` - Shows what went wrong
- `"Error enabling Track Changes:"` - Track Changes issue
- `"Error redacting..."` - Redaction issue

**Common Errors:**

1. **"GeneralException" or "ItemNotFound"**
   - **Cause:** Document might be empty or protected
   - **Solution:** Open a document with text content

2. **"InvalidObjectPath"**
   - **Cause:** Trying to access document elements that don't exist
   - **Solution:** Make sure document has at least one paragraph

3. **"InvalidArgument"**
   - **Cause:** Invalid parameter passed to Word API
   - **Solution:** Check console for specific error details

### Issue 4: No Redaction Happening

**Symptoms:**
- Workflow completes successfully
- Status shows "0 item(s) redacted"
- No changes in document

**Possible Causes:**
1. **No sensitive information found**
   - Check console: `"Found X potential matches"`
   - If 0, document doesn't contain emails/phones/SSNs

2. **Patterns not matching**
   - Check console: `"Document content length: X characters"`
   - Verify document actually has text

**Solution:**
- Test with `Document-To-Be-Redacted.docx` which contains test data
- Check console logs to see what patterns were searched

### Issue 5: Track Changes Not Working

**Symptoms:**
- Status shows: `"Track Changes not available in this Word version"`
- Console shows: `"Track Changes is not supported"`

**Solution:**
- This is expected if Word version doesn't support requirement set 1.5
- Redaction will still work, just without tracking
- Update Word to a newer version if possible

## Quick Diagnostic Checklist

- [ ] Server is running (`npm start`)
- [ ] Task pane is open in Word
- [ ] Browser console is open (F12 or Inspect)
- [ ] No red errors in console
- [ ] Document is open and has content
- [ ] Button is visible and clickable
- [ ] Console shows initialization logs

## Getting Help

If the add-in still doesn't work:

1. **Copy all console logs** (especially errors)
2. **Note what happens** when you click the button
3. **Check the status message** in the task pane
4. **Verify** you're testing with a document that has content

## Test Document

Use `Document-To-Be-Redacted.docx` which contains:
- Email addresses
- Phone numbers  
- Social Security Numbers

This will help verify the redaction is working correctly.

