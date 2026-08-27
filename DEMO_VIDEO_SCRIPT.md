# WebMCP Challenge demo video script

Target length: 2:35–2:50. Record in English or add accurate English subtitles. The video must be public on YouTube and include narration explaining both the product and WebMCP.

## Before recording

1. Open the live app in ChatGPT's in-app browser or Chrome 149+ with WebMCP enabled.
2. Sign in before recording and close or hide unrelated tabs, account details, and private files.
3. Add the generated samples from `public/samples/` if you want to show real local processing: `quarterly-sales.xlsx`, `research-brief.docx`, and `delivery-form.pdf`.
4. Run one light operation before the take so the page is already ready. Start the recording from the working state; remove waiting, loading screens, and live typing in the edit.
5. Record at 1080p/30fps with a clear microphone. Use Windows Snipping Tool (`Win+Shift+R`) or Xbox Game Bar (`Win+G`); no music is needed.

## Shot list and narration

| Time | Screen action | Narration |
| --- | --- | --- |
| 0:00–0:12 | Show the live workbench, sample files, and the `WebMCP ready` status. Immediately ask the agent to list the workspace. | “This is Agent File Workbench, a local-first WebMCP workspace. A person and an agent can work on the same live files and results.” |
| 0:12–0:32 | Show the workspace list and capability discovery for the selected workbook. | “The files stay in the browser workspace. The agent receives a small semantic tool surface instead of installing a task-specific toolchain or guessing the page controls.” |
| 0:32–1:05 | Ask the agent to select `quarterly-sales.xlsx`, run a bounded profile, and summarize the regional warning. Show the profile result and the original file remaining unchanged. | “I ask the agent to inspect the sales workbook and profile it locally. It can sample data, report structure and quality signals, and keep the source version intact.” |
| 1:05–1:45 | Select `research-brief.docx`; ask the agent to fill the template, apply the research report preset, and render a preview. Show the version/history panel. | “Next, the same workspace handles a report. The agent fills a scoped template, applies document formatting, and creates a new version. The human can see the preview instead of trusting an invisible script.” |
| 1:45–2:15 | Ask the agent to validate the new DOCX and convert it to PDF, or inspect/fill `delivery-form.pdf`. Show validation status and the derived artifact. | “The agent validates the result and produces the delivery artifact. Inspection, mutation, preview, validation, and export form one auditable loop.” |
| 2:15–2:35 | Show history, an undo or a human click after an agent operation. | “Human actions and agent calls share the same history. I can review a change, undo it, or continue editing without leaving the workspace.” |
| 2:35–2:50 | Show the footer with eight registered tools and the final preview. | “WebMCP makes the page agent-ready with eight stable tools and progressive capability discovery. Agent File Workbench turns document and data chores into a local, reversible collaboration.” |

## Agent prompts to paste before recording

Use short prompts and paste them before the take, or cut the typing from the final edit:

```text
List the workspace, select quarterly-sales.xlsx, run a bounded profile, and summarize any data-quality warning. Keep the original unchanged.
```

```text
Select research-brief.docx. Fill the client template with Northstar, apply the research report preset, render a preview, and validate the new version. Keep the original version.
```

If real local files are loaded:

```text
Convert the validated research-brief.docx to PDF and keep both versions in the workspace.
```

## Editing and upload checklist

- Keep the first working result inside the first 15 seconds.
- Cut sign-in, file selection dialogs, cold-start waits, dead air, and long typing.
- Add simple captions: `Local-first`, `8 stable WebMCP tools`, `Preview + validate`, `Version history + undo`.
- Do not add copyrighted music or third-party marks.
- Upload to YouTube as **Public**, not private or unlisted.
- Suggested title: `Agent File Workbench — Local-first WebMCP document and data workspace`.
- Suggested description: `A browser-local workspace where people and agents inspect, transform, preview, validate, and export DOCX, PDF, spreadsheets, images, and text through eight stable WebMCP tools. Files stay in the browser workspace. Source: <PUBLIC_REPO_URL>`.
