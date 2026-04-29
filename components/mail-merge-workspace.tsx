export { StrataMailer as MailMergeWorkspace } from "@/components/strata-mailer";
/*
"use client";

import { startTransition, useState, type ChangeEvent } from "react";

import {
  applyMergeTemplate,
  defaultMessageTemplate,
  defaultRecipientsInput,
  defaultSubjectTemplate,
  importRecipientsFromCsv,
  parseRecipientLines,
  type MergeRecipient,
} from "@/lib/outlook/mail-merge";

type ProfileSummary = {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string | null;
};

type MailMergeWorkspaceProps = {
  errorMessage?: string;
  isConnected: boolean;
  missingEnvVars: string[];
  profile?: ProfileSummary;
  statusMessage?: string;
};

function buildFallbackRecipient(profile?: ProfileSummary): MergeRecipient {
  return {
    company: "Northwind Geology",
    email: profile?.mail ?? profile?.userPrincipalName ?? "alex@example.com",
    lineNumber: 1,
    name: profile?.displayName ?? "Alex Rivera",
  };
}
*/

export function MailMergeWorkspace({
  errorMessage,
  isConnected,
  missingEnvVars,
  profile,
  statusMessage,
}: MailMergeWorkspaceProps) {
  const [recipientsInput, setRecipientsInput] = useState(defaultRecipientsInput);
  const [subjectTemplate, setSubjectTemplate] = useState(defaultSubjectTemplate);
  const [messageTemplate, setMessageTemplate] = useState(defaultMessageTemplate);
  const [csvStatus, setCsvStatus] = useState<string>();
  const [csvError, setCsvError] = useState<string>();

  const parsedAudience = parseRecipientLines(recipientsInput);
  const previewRecipient = parsedAudience.recipients[0] ?? buildFallbackRecipient(profile);
  const previewSubject = applyMergeTemplate(subjectTemplate, previewRecipient);
  const previewMessage = applyMergeTemplate(messageTemplate, previewRecipient);
  const senderAddress = profile?.mail ?? profile?.userPrincipalName ?? "Not connected";
  const mergeTags = ["{{name}}", "{{firstName}}", "{{email}}", "{{company}}"];
  const sendDisabled =
    !isConnected ||
    missingEnvVars.length > 0 ||
    parsedAudience.recipients.length === 0 ||
    parsedAudience.invalidLineNumbers.length > 0;

  async function handleCsvUpload(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];

    if (!file) {
      return;
    }

    try {
      const csvText = await file.text();
      const result = importRecipientsFromCsv(csvText);

      if (result.importedCount === 0) {
        setCsvStatus(undefined);
        setCsvError("No valid recipient rows were found in the CSV file.");
        event.target.value = "";
        return;
      }

      startTransition(() => {
        setRecipientsInput(result.recipientLines);
      });

      const skippedSuffix =
        result.skippedRowNumbers.length > 0
          ? ` Skipped invalid rows: ${result.skippedRowNumbers.join(", ")}.`
          : "";

      setCsvError(undefined);
      setCsvStatus(
        `Imported ${result.importedCount} recipient${result.importedCount === 1 ? "" : "s"} from CSV.${skippedSuffix}`,
      );
      event.target.value = "";
    } catch (error) {
      console.error("Failed to import recipient CSV.", error);
      setCsvStatus(undefined);
      setCsvError("The CSV file could not be read. Try saving it again as a standard UTF-8 CSV.");
      event.target.value = "";
    }
  }

  return (
    <main className="mail-shell">
      <div className="mail-layout">
        <aside className="panel rail">
          <div className="rail-block">
            <p className="eyebrow">Outlook Mail Merge</p>
            <h1>Build a campaign, preview variables, and send from Outlook.</h1>
            <p className="lead">
              This interface is designed as the next step after the OAuth proof of concept. It keeps Microsoft
              tokens on the server, gives the user a mail-merge-style workspace, and submits personalized email
              through Microsoft Graph.
            </p>
          </div>

          <div className="rail-block">
            <p className="section-label">Workspace Status</p>
            <div className="stat-grid">
              <div className="mini-card">
                <span>Mailbox</span>
                <strong>{isConnected ? "Connected" : "Waiting"}</strong>
              </div>
              <div className="mini-card">
                <span>Audience Rows</span>
                <strong>{parsedAudience.recipients.length}</strong>
              </div>
              <div className="mini-card">
                <span>Merge Tags</span>
                <strong>{mergeTags.length}</strong>
              </div>
              <div className="mini-card">
                <span>Delivery</span>
                <strong>Server-side</strong>
              </div>
            </div>
          </div>

          <div className="rail-block">
            <p className="section-label">Available Tags</p>
            <div className="tag-list">
              {mergeTags.map((tag) => (
                <span className="tag-chip" key={tag}>
                  {tag}
                </span>
              ))}
            </div>
            <p className="rail-note">
              Audience lines accept `email` only, `name,email`, or `name,email,company`.
            </p>
          </div>

          <div className="rail-block">
            <p className="section-label">Connected Sender</p>
            <div className="identity-card">
              <strong>{profile?.displayName ?? "Connect Outlook"}</strong>
              <span>{senderAddress}</span>
            </div>
            <div className="identity-actions">
              {!isConnected ? (
                <form action="/api/outlook/connect" method="get">
                  <button className="button button-primary" disabled={missingEnvVars.length > 0} type="submit">
                    Connect Outlook
                  </button>
                </form>
              ) : (
                <form action="/api/outlook/disconnect" method="post">
                  <button className="button button-secondary" type="submit">
                    Disconnect Outlook
                  </button>
                </form>
              )}
            </div>
          </div>
        </aside>

        <section className="workspace">
          <section className="panel banner">
            <div className="banner-top">
              <div>
                <p className="eyebrow">Campaign Workspace</p>
                <h2>Draft a personalized outreach run.</h2>
              </div>
              <div className="token-note">Tokens stay server-side. The browser only submits form content.</div>
            </div>

            {missingEnvVars.length > 0 ? (
              <div className="message error">
                Missing environment variables: {missingEnvVars.join(", ")}.
              </div>
            ) : null}
            {statusMessage ? <div className="message success">{statusMessage}</div> : null}
            {errorMessage ? <div className="message error">{errorMessage}</div> : null}
          </section>

          <form className="workspace-grid" action="/api/outlook/send-email" method="post">
            <section className="panel canvas-panel">
              <div className="panel-heading">
                <div>
                  <p className="section-label">Audience</p>
                  <h3>Recipient List</h3>
                </div>
                <div className="audience-meta">
                  <span>{parsedAudience.recipients.length} valid</span>
                  <span>{parsedAudience.invalidLineNumbers.length} invalid</span>
                </div>
              </div>

              <label className="field">
                <span>Paste one recipient per line</span>
                <textarea
                  className="text-area audience-input"
                  name="recipients"
                  onChange={(event) => setRecipientsInput(event.target.value)}
                  placeholder="Asha Patel,asha@example.com,Northwind"
                  required
                  rows={9}
                  value={recipientsInput}
                />
              </label>

              <div className="import-strip">
                <div>
                  <p className="section-label">CSV Import</p>
                  <p className="import-copy">
                    Upload a CSV with columns like `name`, `email`, and `company`, or a simple first-row data list.
                  </p>
                </div>
                <label className="button button-secondary file-button">
                  Import CSV
                  <input accept=".csv,text/csv" className="file-input" onChange={handleCsvUpload} type="file" />
                </label>
              </div>

              {csvStatus ? <div className="message success">{csvStatus}</div> : null}
              {csvError ? <div className="message error">{csvError}</div> : null}

              {parsedAudience.invalidLineNumbers.length > 0 ? (
                <div className="message error">
                  Fix invalid audience rows: {parsedAudience.invalidLineNumbers.join(", ")}.
                </div>
              ) : (
                <div className="message info">
                  Example format: `Asha Patel,asha@example.com,Northwind Geology`
                </div>
              )}
            </section>

            <section className="panel canvas-panel">
              <div className="panel-heading">
                <div>
                  <p className="section-label">Message</p>
                  <h3>Subject and Body</h3>
                </div>
                <div className="pill">Plain text</div>
              </div>

              <label className="field">
                <span>Subject template</span>
                <input
                  className="text-input"
                  name="subject"
                  onChange={(event) => setSubjectTemplate(event.target.value)}
                  placeholder="Subject line"
                  required
                  type="text"
                  value={subjectTemplate}
                />
              </label>

              <label className="field">
                <span>Message template</span>
                <textarea
                  className="text-area message-input"
                  name="message"
                  onChange={(event) => setMessageTemplate(event.target.value)}
                  placeholder="Write your message with merge tags"
                  required
                  rows={14}
                  value={messageTemplate}
                />
              </label>
            </section>

            <section className="panel preview-panel">
              <div className="panel-heading">
                <div>
                  <p className="section-label">Preview</p>
                  <h3>Resolved with the first recipient</h3>
                </div>
                <div className="recipient-pill">{previewRecipient.email}</div>
              </div>

              <div className="preview-meta">
                <div>
                  <span>Name</span>
                  <strong>{previewRecipient.name || "Not provided"}</strong>
                </div>
                <div>
                  <span>Company</span>
                  <strong>{previewRecipient.company || "Not provided"}</strong>
                </div>
              </div>

              <div className="preview-card">
                <p className="preview-label">Subject</p>
                <h4>{previewSubject}</h4>
                <p className="preview-label">Message</p>
                <pre>{previewMessage}</pre>
              </div>
            </section>

            <section className="panel profile-panel">
              <div className="panel-heading">
                <div>
                  <p className="section-label">Sender</p>
                  <h3>Outlook Account</h3>
                </div>
              </div>

              {profile ? (
                <dl className="profile-list">
                  <div>
                    <dt>Display Name</dt>
                    <dd>{profile.displayName}</dd>
                  </div>
                  <div>
                    <dt>Email</dt>
                    <dd>{profile.mail ?? profile.userPrincipalName}</dd>
                  </div>
                  <div>
                    <dt>User Principal Name</dt>
                    <dd>{profile.userPrincipalName}</dd>
                  </div>
                  <div>
                    <dt>Microsoft Graph ID</dt>
                    <dd>{profile.id}</dd>
                  </div>
                </dl>
              ) : (
                <p className="empty-copy">Connect Outlook to send personalized mail from the signed-in mailbox.</p>
              )}
            </section>

            <section className="panel action-panel">
              <div className="panel-heading">
                <div>
                  <p className="section-label">Run</p>
                  <h3>Send Mail Merge</h3>
                </div>
                <div className="pill">{isConnected ? "Ready when valid" : "Connection required"}</div>
              </div>

              <ul className="action-list">
                <li>{parsedAudience.recipients.length} valid recipients will be processed one by one.</li>
                <li>Each email is personalized on the server using the merge tags shown in the sidebar.</li>
                <li>Invalid rows block the send so the user can correct the audience first.</li>
              </ul>

              <div className="actions">
                <button className="button button-primary" disabled={sendDisabled} type="submit">
                  Send Personalized Emails
                </button>
              </div>
            </section>
          </form>
        </section>
      </div>
    </main>
  );
}
