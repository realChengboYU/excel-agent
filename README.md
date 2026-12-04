# Excel Agent MVP

An Excel-style editable table (AdaptTable) on the left and an AI assistant
(assistant-ui) chat panel on the right. The agent edits the table by talking;
data can be loaded from a custom-style CSV. Backend is FastAPI, powered by a
locally-deployed OpenAI-compatible model.

## Ports

- Frontend (Vite): http://127.0.0.1:5177
- Backend (FastAPI): http://127.0.0.1:8642

## Setup

See the design doc (`docs/superpowers/specs/2026-12-04-adaptable-excel-agent-design.md`)
and the implementation plan (`docs/superpowers/plans/2026-12-04-adaptable-excel-agent.md`).

(Full setup steps are finalized in the last task.)
