# C100 candidate review

The Membership Committee's candidate review page, open to reviewers without a Claude login.

- `index.html` is the page. It holds no candidate data.
- `config.js` holds the address of the sign-in and scoring service.
- `apps-script/Code.gs` is that service. It runs as a Google Apps Script attached to the owner's private
  "C100 Candidate Review: Site Database" Google Sheet.

## How access works

1. A reviewer types their email address on the page.
2. If the address is on the sheet's **Reviewers** tab with Active set to Yes, the service emails a six-digit code.
3. The code signs them in, and their browser stays signed in until Jan 11, 2027.
4. Only then does the service send the candidate profiles. Each reviewer gets back only their own scores.
   The owner (Role set to Owner) also sees the committee results.

To remove someone, set Active to No on the Reviewers tab. Their access ends at once.

## Where things are stored

- Candidate profiles: a private JSON file in the owner's Google Drive.
- Scores: the **Scores** tab (one row per reviewer) and the readable **Scores table** tab.
- Sign-ins: the **Sessions** tab stores only scrambled session keys.
