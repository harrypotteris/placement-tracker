# Placement Tracker

Turns long college placement mail threads into job cards with CTC, deadline and apply details.

![Placement Tracker with sample data](Screenshot%202027-01-01%20204949.png)

> **Note:** This screenshot is not real data. Company names and packages are made up, and the image was edited with AI for illustration.

## How it works
Gmail → Google Sheet → LLM extraction → web app with job cards

- Fetches new placement mails every hour
- Updates the same card when a reply in the thread extends a deadline
- Tracks jobs as Open, Ongoing, Done or Closed

## Setup
1. Create a Google Sheet and open Extensions → Apps Script.
2. Add the `.gs` files and `Index.html`.
3. In Project Settings → Script properties, add `NVIDIA_KEY`.
4. Change the sender address in `Code.gs`.
5. Run `fetchMails`, then `buildJobs` until it logs `0 left`.
6. Run `setupAuto` once.
7. Deploy as a web app: Execute as **Me**, access **Only myself**.

## Evaluation
Tested on 45 real placement mails, before the latest prompt changes:

| Field | Correct |
|---|---|
| Company | 44/45 |
| Deadline date | 34/36 mails with a deadline |
| CTC | 8/11 mails stating a CTC |

Shorter or longer forms of a company name count as correct.

## Limitations
- The model can be wrong, so check the original mail before relying on a deadline.
- Mails listing several salary figures were the main weakness.
- Mail text is sent to NVIDIA's API. Email addresses and roll numbers are masked where matched, but names and phone numbers may be sent.

## Built with
Google Apps Script, Google Sheets, NVIDIA Nemotron, HTML/CSS/JavaScript
