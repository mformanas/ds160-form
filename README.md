# DS-160 questionnaire

A phone-friendly form that collects the details needed for a US visa DS-160, with the questions shown in English and an Indian language of your choice.

- `index.html` is the whole form. Answers save on the phone until the person taps **Send my answers**.
- `apps-script/Code.gs` goes in the Google Sheet (Extensions > Apps Script). It only writes rows to a `Responses` tab and can't be used to read the Sheet.

The form never asks for passport, Aadhaar, visa or bank numbers.
