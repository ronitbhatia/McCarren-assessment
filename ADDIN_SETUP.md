# How to Remove Old Add-in and Load New One

## Step 1: Remove the Old Add-in from Word

### In Word Desktop:

1. **Open Microsoft Word**
2. Go to **Insert** tab → Click **My Add-ins** (or **Add-ins**)
3. Click on **My Add-ins** tab (or **STORE** → **My Add-ins**)
4. Find the old "Document Redaction Add-in" or "Add headers" add-in
5. Right-click on it → Select **Remove** (or click the **...** menu → **Remove**)
6. Confirm removal if prompted

### Alternative Method (Clear All Sideloaded Add-ins):

1. Close Word completely
2. Navigate to the Office cache folder:
   - **Windows**: `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`
   - **macOS**: `~/Library/Containers/com.microsoft.Word/Data/Library/Application Support/Microsoft/Office/16.0/Wef/`
3. Delete the folder contents (or the entire Wef folder)
4. Restart Word

## Step 2: Load the New Add-in

### Method 1: Automatic Sideloading (Recommended)

1. Make sure the dev server is running:
   ```bash
   npm start
   ```

2. The add-in should automatically sideload to Word
3. If Word opens automatically, you're done!

### Method 2: Manual Sideloading

1. **Start the dev server** (if not already running):
   ```bash
   npm start
   ```

2. **Open Microsoft Word**

3. Go to **Insert** → **My Add-ins** → **Upload My Add-in**

4. Navigate to your project folder and select:
   ```
   /Users/ronitbhatia/Desktop/McCarren/office-challenge/manifest.xml
   ```

5. Click **Upload**

6. The add-in will appear in your ribbon under the **Home** tab

## Step 3: Verify the New Add-in is Working

1. Go to the **Home** tab in Word
2. Look for the **"Document Redaction"** group in the ribbon
3. Click **"Show Redaction Panel"** button
4. The task pane should open on the right side
5. Click **"Redact Document"** to test

## Troubleshooting

### If the old add-in still appears:

1. **Close Word completely** (quit the application)
2. **Clear Office cache** (see Step 1, Alternative Method)
3. **Restart Word**
4. **Load the new add-in** again

### If you get "Add-in already installed" error:

1. Remove the old add-in first (Step 1)
2. Wait a few seconds
3. Try loading again

### If the add-in doesn't appear in the ribbon:

1. Check that the manifest.xml is valid:
   ```bash
   npm run validate
   ```

2. Make sure the dev server is running on `https://localhost:3000`

3. Check Word's add-in settings:
   - **File** → **Options** → **Add-ins**
   - Look for "Document Redaction Add-in" in the list

## Quick Reset (Nuclear Option)

If nothing works, completely reset Office Add-ins:

1. **Stop the dev server**: `npm stop`
2. **Close Word completely**
3. **Delete Office cache** (see Step 1, Alternative Method)
4. **Restart your computer** (optional but helps)
5. **Start fresh**: `npm start`
6. **Load the add-in manually** (Method 2 above)

