# RegexFlow

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

RegexFlow is a Google Sheets add-on for power users who need to perform complex find and replace operations using regular expressions. It provides a user-friendly interface for building and testing regex patterns, and for applying them to a sheet in bulk. The add-on also includes a live preview feature that shows the user what changes will be made before they are applied.

## 2. Core Features

*   **Regex Studio:**
    *   A dedicated interface for building and testing regular expressions.
    *   Syntax highlighting for regex patterns.
    *   A cheat sheet with common regex patterns.
*   **Bulk Find/Replace:**
    *   Apply a regex find and replace operation to an entire sheet, a specific range, or a selection.
    *   Option to perform case-sensitive or case-insensitive matching.
*   **Live Preview:**
    *   See a real-time preview of the changes that will be made to the sheet.
    *   The preview will highlight the cells that will be modified.
*   **Per-Change Undo:**
    *   An audit log of all changes made by the add-on.
    *   The ability to undo individual changes from the audit log.

## 3. Technical Stack

*   **Backend:** Google Apps Script.
*   **Frontend:** A custom sidebar built with HTML Service. The live preview will be implemented using a combination of Apps Script and client-side JavaScript.
*   **Data Storage:** The audit log will be stored in a hidden sheet. User-defined regex patterns can be stored in `PropertiesService`.

## 4. Implementation Roadmap

### Phase 1: Core Functionality (MVP)
*   Implement the basic find and replace functionality with regex support.
*   Create a simple sidebar UI for entering the regex pattern and the replacement string.

### Phase 2: Live Preview
*   Add the live preview feature to the sidebar.
*   The preview will show a diff of the original and modified data.

### Phase 3: Regex Studio
*   Build the Regex Studio interface with syntax highlighting and a cheat sheet.

### Phase 4: Audit Log and Undo
*   Implement the audit log and the per-change undo functionality.

## 5. Market and Competition

*   **Target Audience:** Developers, data analysts, and other power users of Google Sheets.
*   **Key Competitors:** While the native find and replace feature in Google Sheets supports regex, it is limited. Some features of RegexFlow are available in larger tool suites like Ablebits Power Tools.
*   **Competitive Advantage:**
    *   **Focused on Regex:** A dedicated tool for working with regular expressions.
    *   **User-Friendly:** A more intuitive and powerful interface than the native find and replace feature.
    *   **Safe:** The live preview and undo features make it safe to perform bulk operations.

## 6. Go-To-Market Strategy

*   **Positioning:** "The ultimate find and replace tool for Google Sheets."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials and examples of how to use regex for common data cleaning tasks.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **Script runtime:** Bulk operations on very large datasets could be slow.
*   **Important Considerations:**
    *   The add-on will need to be carefully designed to provide a good user experience, especially the live preview feature.
