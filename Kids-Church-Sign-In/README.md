# The Fields Church Kids Church Sign-In

Parents scan the QR code and enter their family surname and registered parent or guardian contact number. They select the children attending and sign them in together. The contact number is retained to limit lookups to a matched family. Only matching children’s names, today’s attendance status and the names of missing required fields are returned; stored dates of birth, contact details and medical information are not returned to parents.

The **New family / add a child** option lets parents register one or more new children and sign them in together. Existing families can use it to add a previously unregistered child. Guardian name and contact number are shared across the new children. Each child needs their full name, valid date of birth and allergy answer; Yes requires allergy details. Changes to completed existing details go through a leader. Missing required details are requested for each selected child before family sign-in completes.

Leaders enter the leader PIN to unlock the attendance list, register, editing controls and label printing. Every request for those records or actions checks the leader session on the server. New child records require a valid date of birth and an answer to “Does your child have any allergies?”. Answering Yes also requires allergy details. Other medical notes remain optional.

## Deploy the parent and leader version

1. Replace **both** `Code.gs` and `Index.html` in the existing Apps Script project with these updated files, and save them before changing deployment access.
2. In **Project Settings → Script properties**, set `ATTENDANCE_SPREADSHEET_ID` to `1CCmCcvtFc0IfFw7wF7IFtHERD8ruDWB3gy72N13QFy0` and set `LEADER_PRINT_PIN` to a private PIN of at least six digits. This existing property now controls the full leader area.
3. In **Deploy → Manage deployments**, edit the existing web app deployment and select **New version**. Set **Execute as** to **Me** (the church spreadsheet owner) and **Who has access** to **Anyone** so parents can open the form without a Google account. The Workspace administrator controls whether this deployment option is available.
4. Keep the attendance spreadsheet’s **General access** set to **Restricted**. The web app uses the owner’s permission to record attendance. Parents use the public parent form.
5. Deploy and copy the displayed **Web app URL**. Open that URL in a private browser window while signed out of Google and complete the checks below. Use this deployment URL as the QR destination. Confirm the QR destination if the displayed URL differs from the previous deployment URL.
6. In Google Sheets, set the spreadsheet’s time zone to **Sydney** under **File → Settings**. The app records the Sydney service date, and attendance history stays in the spreadsheet.

## Check after deployment

- A signed-out visitor sees the family-surname and registered-contact form, plus **New family / add a child**. The register, attendance list, other families’ details and print controls are hidden.
- Correct details reveal matching family members. Select one or several children, then sign them in. Check the new attendance rows from a leader session or the spreadsheet. Unselected children remain unchanged. A repeated sign-in keeps one Yes mark per child for that Sydney day, without adding another child row or date column.
- Incorrect details or a family with only archived records show a generic request to check the details or speak to a leader. A family lookup uses a ten-minute token with a separate reference for each matching child. Parents can complete only originally missing fields that are still missing. Existing values and the register stay in the leader area. A child already signed out today needs leader help to return.
- Use **New family / add a child** to register two synthetic test siblings. Check **Add another child**, removal, mandatory fields and Yes/No allergy details. Retry a submitted form and confirm it does not create duplicate register or attendance rows. A new form for an existing child with the same name and contact is refused; it cannot edit that child.
- **Leader access** plus the PIN reveals the leader screens. Check both new-child entry points require date of birth and the allergy answer, that Yes requires details, and that an invalid or future date is rejected. Check a legacy child with missing fields receives the completion questions on their family card and signs in after submitting them. Unselecting a child removes the requirement to complete that child’s missing fields for this sign-in.
- **Lock leader access** clears loaded register and attendance data, closes label tabs opened by that page and returns to the parent form. Lock before handing a leader device to parents. Reloading also returns to the parent view.
- Each leader device unlocks separately. Sessions expire after at most one hour. Changing `LEADER_PRINT_PIN` invalidates existing sessions.

Five incorrect leader PIN attempts within 15 minutes temporarily block further unlock attempts. Family lookups, new-family registration submissions and legacy single-child lookups share a limit of ten attempts per contact number within a 15-minute window, with a generic message when the limit is reached.

## Existing records

The app uses the original **Register** tab (ID `1731272212`) and **Attendance** tab (ID `531397003`) in the church spreadsheet, selected by their stable tab IDs. Renaming either tab does not change the destination. The app refuses a different spreadsheet or a missing original tab and never creates a replacement tab. The Register uses the ten headings shown above. Attendance uses the original grid headings **Name**, **Surname**, **Age**, **Parent / Guardian**, **Contact**, followed by Sunday date columns from F onward. Dates may be real Sheets dates or DD/MM/YYYY text. A new date column is appended only when that date is absent. Date columns copy formatting and width from the first existing Sunday column (F), and alternating row banding extends to cover new dates and children. Yes marks are green, bold and centred. A leader’s Refresh Attendance also repairs the current date column’s formatting without changing values or timestamp notes. Each sign-in writes **Yes** in the matching child/date cell; previous Sunday marks are preserved. New children receive a row when first signed in.

Stable child IDs are stored in notes on Attendance name cells, and sign-in/out timestamps are stored in notes on the Yes cells. Existing human notes are retained. Initial row matching uses full name plus matching guardian name or normalised contact; ambiguous rows are refused for leader review. After binding, leader changes to names or contact details do not create another attendance row. Legacy manual Yes marks count as attendance without invented sign-in times. Sign-out retains the Yes mark. Keep the app metadata in these notes when editing the sheet. Child IDs connect the two tabs. Keep the duplicate tabs until any unique records or updated details in them have been reconciled with the originals. This routing update does not migrate or delete existing records. For register imports, preserve unique IDs in Register, store dates of birth as plain-text `YYYY-MM-DD`, and keep contact numbers as plain text so leading zeroes are retained. Parents use the contact number recorded for their child. The entered surname must match the end of either the child’s full name or the guardian’s full name, allowing siblings with different surnames to match through their guardian. Only records matching both surname and contact are shown. Common Australian `+61` and `04` mobile formats are matched consistently.

The update adds **Has allergies** and **Allergy details** after the original eight register columns. Existing medical notes and IDs are preserved. Blank legacy allergy answers are treated as unanswered, so parents confirm Yes or No at their next sign-in.

The missing-detail prompt covers date of birth, guardian name and the allergy answer or allergy details. Parents can fill fields that are still missing. Completed fields remain editable through a leader. If the stored contact number or child name is missing, a leader must identify and update the record first so the parent can match it.

Parent updates and attendance saves can be retried. All selected children are validated before any updates begin. If a spreadsheet write fails part way through, retry the same form to finish remaining writes without duplicate attendance. New-family forms keep stable registration references during retries and never overwrite an existing record. A concurrent leader update takes precedence over an older missing-detail form.

## End-of-session sign-out

After escorting children back to church, a leader can tap **Sign out all** and confirm. It records a sign-out time for every child still signed in for the current Sydney date. Previously signed-out children keep their original times. Repeating the operation completes any remaining sign-outs.

## Leader printing

Leaders can tap **Label** beside an attendee or use **Print Name Tags** to select several children. Present children are preselected, so select the children who need a label for that print run. Each tag is a black-and-white PDF page measuring **62 × 29 mm**.

On a supported iPhone or iPad, tap **Print name tags** in the new tab, choose **Print** in the system share sheet and select **Brother QL-810W**. The device and printer use the same Wi-Fi network. Check a physical tag on the actual printer after deployment.

The app needs an internet connection. A failed save shows a message so a leader can retry and verify attendance.

## Local validation

Run `node Kids-Church-Sign-In/tests/attendance-grid.test.cjs` from the repository root to check the original grid adapter using synthetic records. Live Apps Script and device verification is still required after deployment.
