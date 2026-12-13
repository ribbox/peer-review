export default function Page() {
  return (
    <>
      <div id="name-gate" className="gate" hidden>
        <div className="gate-card">
          <p className="brand">Peer Review</p>
          <h1>Join this review</h1>
          <p className="lede">
            Enter the name that will appear on your comments and suggestions. No
            login is required.
          </p>
          <form id="name-form">
            <label htmlFor="display-name">Display name</label>
            <input
              id="display-name"
              name="display-name"
              type="text"
              maxLength={80}
              autoComplete="nickname"
              required
              placeholder="e.g. Alex Chen"
            />
            <button type="submit">Continue</button>
          </form>
        </div>
      </div>

      <div id="app" className="app" hidden>
        <header className="topbar">
          <div className="topbar-brand">
            <span className="mark" aria-hidden="true"></span>
            <div>
              <strong>Peer Review</strong>
              <span id="doc-title" className="doc-title">
                No document
              </span>
            </div>
          </div>
          <div className="topbar-actions">
            <label className="review-switcher" title="Active review">
              <span className="sr-only">Review</span>
              <select id="review-select" aria-label="Active review">
                <option value="">No reviews yet</option>
              </select>
            </label>
            <span
              id="presence"
              className="presence"
              title="Connected reviewers"
            ></span>
            <span id="conn-status" className="conn" data-state="connecting">
              Connecting…
            </span>
            <label className="upload-btn" title="Start a new review with a document">
              New review
              <input
                id="file-input"
                type="file"
                accept=".xlsx,.docx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
              />
            </label>
            <label
              className="ghost-btn replace-btn"
              title="Replace the document in the active review"
              id="replace-label"
              hidden
            >
              Replace
              <input
                id="replace-input"
                type="file"
                accept=".xlsx,.docx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
              />
            </label>
            <button
              type="button"
              id="delete-review"
              className="ghost-btn"
              hidden
              title="Delete this review"
            >
              Delete
            </button>
            <a id="download-link" className="ghost-btn" href="api/download" hidden>
              Download
            </a>
            <div id="export-menu" className="export-menu" hidden>
              <button
                type="button"
                id="export-toggle"
                className="ghost-btn"
                aria-haspopup="true"
                aria-expanded="false"
              >
                Export review
              </button>
              <div id="export-dropdown" className="export-dropdown" hidden>
                <a
                  href="api/export?format=json"
                  download="peer-review-comments.json"
                >
                  JSON (nested)
                </a>
                <a
                  href="api/export?format=xlsx"
                  download="peer-review-comments.xlsx"
                >
                  Excel (.xlsx)
                </a>
              </div>
            </div>
            <button type="button" id="change-name" className="ghost-btn">
              Name
            </button>
          </div>
        </header>

        <nav id="sheet-tabs" className="sheet-tabs" aria-label="Sheets"></nav>

        <main className="workspace">
          <section className="grid-pane">
            <div id="grid-wrap" className="grid-wrap">
              <p id="empty-state" className="empty">
                Start a <strong>New review</strong> with a multi-sheet{' '}
                <code>.xlsx</code> or a Word <code>.docx</code>. Switch reviews
                from the top bar to work on several documents at once.
              </p>
              <table id="sheet-grid" className="sheet-grid" hidden>
                <thead></thead>
                <tbody></tbody>
              </table>
              <div id="word-wrap" className="word-wrap" hidden>
                <aside
                  id="word-outline"
                  className="word-outline"
                  aria-label="Outline"
                ></aside>
                <article
                  id="word-doc"
                  className="word-doc"
                  aria-label="Document"
                ></article>
              </div>
            </div>
          </section>

          <aside className="side-pane" aria-label="Review panel">
            <div className="side-head">
              <h2>Review</h2>
              <p id="selection-label" className="muted">
                Select a cell, row, or paragraph
              </p>
            </div>

            <div className="side-block">
              <h3>Comment</h3>
              <fieldset id="comment-category" className="category-fieldset" disabled>
                <legend>Category</legend>
                <label className="category-option">
                  <input type="radio" name="comment-category" value="min" />
                  <span className="cat-badge cat-min" title="Minor">
                    @min
                  </span>
                  <span className="cat-desc">Minor</span>
                </label>
                <label className="category-option">
                  <input type="radio" name="comment-category" value="maj" />
                  <span className="cat-badge cat-maj" title="Major">
                    @maj
                  </span>
                  <span className="cat-desc">Major</span>
                </label>
                <label className="category-option">
                  <input
                    type="radio"
                    name="comment-category"
                    value="cmt"
                    defaultChecked
                  />
                  <span className="cat-badge cat-cmt" title="Comment">
                    @cmt
                  </span>
                  <span className="cat-desc">Comment</span>
                </label>
              </fieldset>
              <textarea
                id="comment-text"
                rows={3}
                maxLength={2000}
                placeholder="Leave a review comment…"
                disabled
              ></textarea>
              <div className="side-row">
                <label className="check">
                  <input type="checkbox" id="comment-row-scope" disabled />
                  Entire row
                </label>
                <button type="button" id="comment-submit" disabled>
                  Post comment
                </button>
              </div>
            </div>

            <div className="side-block">
              <h3>Line OK</h3>
              <p id="row-ok-hint" className="hint">
                Mark this row as OK for your review. Multiple reviewers can each
                tick their own box.
              </p>
              <label className="check ok-check">
                <input type="checkbox" id="row-ok-check" disabled />
                <span id="row-ok-label">This line is OK</span>
              </label>
              <p id="row-ok-list" className="ok-list muted" aria-live="polite"></p>
            </div>

            <div className="side-block">
              <h3>Suggestion</h3>
              <p id="suggestion-hint" className="hint">
                Writes into the <strong>Suggestions</strong> column for the
                selected row, attributed to you.
              </p>
              <textarea
                id="suggestion-text"
                rows={3}
                maxLength={2000}
                placeholder="Proposed change for this row…"
                disabled
              ></textarea>
              <button type="button" id="suggestion-submit" disabled>
                Add suggestion
              </button>
            </div>

            <div className="side-block comments-block">
              <h3>Comments on selection</h3>
              <ul id="comment-list" className="comment-list"></ul>
            </div>
          </aside>
        </main>
      </div>

      <script src="app.js" defer />
    </>
  );
}
