# Generates the TechNext blank legal/official document templates.
# One content definition -> both .md (for AI input) and .docx (to send).
$ErrorActionPreference = 'Stop'

$hub  = "G:\Shared drives\Marketing\00. TechNext Folder\04. TechNext Branding\Brand Hub"
$docs = "$hub\docs"
New-Item -ItemType Directory -Force -Path $docs | Out-Null

$ENTITY  = 'TechNext Pte. Ltd.'
$UEN     = '202699888G'
$ADDR1   = '261 Waterloo Street #03-36'
$ADDR2   = 'Singapore 180261'
$FOOTER  = "$ENTITY  ·  UEN $UEN  ·  $ADDR1, $ADDR2"

# Each doc: file, title, kind, purpose, then blocks.
# Block types: h = section heading, p = paragraph, f = labelled field, t = two-col table rows,
#              n = numbered clause placeholder, sig = signature block
$TEMPLATES = @(
  @{ file='letterhead'; title='[DOCUMENT TITLE]'; kind='Letterhead'
     purpose='The base page format. Start here for anything not covered by another template.'
     blocks=@(
       @{t='f'; k='Date';        v='[DD Month YYYY]'}
       @{t='f'; k='Reference';   v='[TN-YYYY-NNN]'}
       @{t='h'; v='[SECTION HEADING]'}
       @{t='p'; v='[Body text. Keep paragraphs short. Replace every bracketed placeholder before sending.]'}
       @{t='h'; v='[SECTION HEADING]'}
       @{t='p'; v='[Body text.]'}
       @{t='sig'; a='TechNext Pte. Ltd.'; b='[COUNTERPARTY NAME]'}
     )}

  @{ file='formal-letter'; title='[SUBJECT OF LETTER]'; kind='Formal letter'
     purpose='Client and third-party correspondence: cover letters, notices, confirmations.'
     blocks=@(
       @{t='f'; k='Date';      v='[DD Month YYYY]'}
       @{t='f'; k='Reference'; v='[TN-YYYY-NNN]'}
       @{t='p'; v='[Recipient name]'}
       @{t='p'; v='[Recipient job title]'}
       @{t='p'; v='[Company name]'}
       @{t='p'; v='[Address line 1]'}
       @{t='p'; v='[Address line 2]'}
       @{t='p'; v='Dear [Name],'}
       @{t='p'; v='[Opening paragraph — state why you are writing in one sentence.]'}
       @{t='p'; v='[Middle paragraph — the detail, context or request.]'}
       @{t='p'; v='[Closing paragraph — the specific next step and who owns it.]'}
       @{t='p'; v='Yours sincerely,'}
       @{t='p'; v='[Your name]'}
       @{t='p'; v='[Your job title], TechNext Pte. Ltd.'}
     )}

  @{ file='nda-mutual'; title='MUTUAL NON-DISCLOSURE AGREEMENT'; kind='NDA (mutual)'
     purpose='Before sharing anything confidential in either direction. Both parties are bound.'
     blocks=@(
       @{t='f'; k='Agreement date'; v='[DD Month YYYY]'}
       @{t='h'; v='PARTIES'}
       @{t='p'; v="Party A:  $ENTITY (UEN $UEN), $ADDR1, $ADDR2."}
       @{t='p'; v='Party B:  [Legal entity name] ([Registration number]), [Registered address].'}
       @{t='h'; v='CLAUSES'}
       @{t='n'; v='Definition of Confidential Information — [to be completed]'}
       @{t='n'; v='Permitted use and purpose — [to be completed]'}
       @{t='n'; v='Obligations of the receiving party — [to be completed]'}
       @{t='n'; v='Exclusions from confidentiality — [to be completed]'}
       @{t='n'; v='Term and survival — [to be completed]'}
       @{t='n'; v='Return or destruction of materials — [to be completed]'}
       @{t='n'; v='No licence or transfer of rights — [to be completed]'}
       @{t='n'; v='Governing law and jurisdiction — [to be completed]'}
       @{t='sig'; a="$ENTITY"; b='[PARTY B LEGAL NAME]'}
     )}

  @{ file='service-agreement'; title='SERVICE AGREEMENT'; kind='Service agreement'
     purpose='The master terms for an engagement. Pair it with a Statement of Work per project.'
     blocks=@(
       @{t='f'; k='Agreement date'; v='[DD Month YYYY]'}
       @{t='f'; k='Reference';      v='[TN-SA-YYYY-NNN]'}
       @{t='h'; v='PARTIES'}
       @{t='p'; v="Service provider:  $ENTITY (UEN $UEN), $ADDR1, $ADDR2."}
       @{t='p'; v='Client:  [Legal entity name] ([Registration number]), [Registered address].'}
       @{t='h'; v='CLAUSES'}
       @{t='n'; v='Scope of services — [to be completed; or reference the attached Statement of Work]'}
       @{t='n'; v='Term and commencement — [to be completed]'}
       @{t='n'; v='Fees, invoicing and payment terms — [to be completed]'}
       @{t='n'; v='Client responsibilities and dependencies — [to be completed]'}
       @{t='n'; v='Change control — [to be completed]'}
       @{t='n'; v='Intellectual property and ownership of deliverables — [to be completed]'}
       @{t='n'; v='Confidentiality — [to be completed, or reference the executed NDA]'}
       @{t='n'; v='Data protection and security — [to be completed]'}
       @{t='n'; v='Warranties — [to be completed]'}
       @{t='n'; v='Limitation of liability — [to be completed]'}
       @{t='n'; v='Termination — [to be completed]'}
       @{t='n'; v='Governing law and dispute resolution — [to be completed]'}
       @{t='h'; v='SCHEDULES'}
       @{t='p'; v='Schedule 1 — Statement of Work'}
       @{t='p'; v='Schedule 2 — Fees and payment schedule'}
       @{t='sig'; a="$ENTITY"; b='[CLIENT LEGAL NAME]'}
     )}

  @{ file='statement-of-work'; title='STATEMENT OF WORK'; kind='Statement of Work'
     purpose='What will actually be built, by when, for how much. Sits under a Service Agreement.'
     blocks=@(
       @{t='f'; k='SOW reference';      v='[TN-SOW-YYYY-NNN]'}
       @{t='f'; k='Under agreement';    v='[TN-SA-YYYY-NNN]'}
       @{t='f'; k='Client';             v='[Legal entity name]'}
       @{t='f'; k='Effective date';     v='[DD Month YYYY]'}
       @{t='h'; v='BACKGROUND'}
       @{t='p'; v='[One paragraph: the problem this engagement solves, in the client''s own terms.]'}
       @{t='h'; v='SCOPE OF WORK'}
       @{t='n'; v='[Workstream or deliverable]'}
       @{t='n'; v='[Workstream or deliverable]'}
       @{t='n'; v='[Workstream or deliverable]'}
       @{t='h'; v='OUT OF SCOPE'}
       @{t='p'; v='[List explicitly. Anything not written here is a change request.]'}
       @{t='h'; v='DELIVERABLES AND MILESTONES'}
       @{t='t'; rows=@(
           @('Deliverable','Due date','Acceptance criteria'),
           @('[Deliverable]','[DD Mon YYYY]','[How the client confirms it is done]'),
           @('[Deliverable]','[DD Mon YYYY]','[How the client confirms it is done]'))}
       @{t='h'; v='CLIENT DEPENDENCIES'}
       @{t='p'; v='[Access, data, approvals or people TechNext needs, and by when.]'}
       @{t='h'; v='FEES'}
       @{t='t'; rows=@(
           @('Item','Basis','Amount (SGD)'),
           @('[Item]','[Fixed / day rate / monthly]','[0.00]'),
           @('Total','','[0.00]'))}
       @{t='h'; v='ASSUMPTIONS'}
       @{t='p'; v='[Anything the estimate depends on. If an assumption fails, so does the timeline.]'}
       @{t='sig'; a="$ENTITY"; b='[CLIENT LEGAL NAME]'}
     )}

  @{ file='quotation'; title='QUOTATION'; kind='Quotation'
     purpose='A priced offer with an expiry date. Not an invoice and not a contract.'
     blocks=@(
       @{t='f'; k='Quotation number'; v='[TN-Q-YYYY-NNN]'}
       @{t='f'; k='Date issued';      v='[DD Month YYYY]'}
       @{t='f'; k='Valid until';      v='[DD Month YYYY]'}
       @{t='f'; k='Prepared for';     v='[Contact name], [Company name]'}
       @{t='f'; k='Prepared by';      v='[Your name], TechNext Pte. Ltd.'}
       @{t='h'; v='SUMMARY'}
       @{t='p'; v='[One or two sentences on what is being quoted and the outcome it delivers.]'}
       @{t='h'; v='ITEMS'}
       @{t='t'; rows=@(
           @('Description','Qty','Unit price (SGD)','Amount (SGD)'),
           @('[Item description]','[1]','[0.00]','[0.00]'),
           @('[Item description]','[1]','[0.00]','[0.00]'),
           @('Subtotal','','','[0.00]'),
           @('GST [rate]%','','','[0.00]'),
           @('Total','','','[0.00]'))}
       @{t='h'; v='INCLUSIONS'}
       @{t='p'; v='[What the price covers.]'}
       @{t='h'; v='EXCLUSIONS'}
       @{t='p'; v='[What it does not cover — third-party licences, hosting, hardware, travel.]'}
       @{t='h'; v='PAYMENT TERMS'}
       @{t='p'; v='[e.g. 50% on signature, 50% on acceptance. Net [N] days.]'}
       @{t='h'; v='ACCEPTANCE'}
       @{t='p'; v='To accept this quotation, sign below and return a copy to [email].'}
       @{t='sig'; a="$ENTITY"; b='[CLIENT LEGAL NAME]'}
     )}

  @{ file='invoice'; title='INVOICE'; kind='Invoice'
     purpose='A request for payment against work already agreed or delivered.'
     blocks=@(
       @{t='f'; k='Invoice number'; v='[TN-INV-YYYY-NNN]'}
       @{t='f'; k='Invoice date';   v='[DD Month YYYY]'}
       @{t='f'; k='Due date';       v='[DD Month YYYY]'}
       @{t='f'; k='Reference';      v='[PO number / SOW reference]'}
       @{t='h'; v='BILL TO'}
       @{t='p'; v='[Legal entity name]'}
       @{t='p'; v='[Registered address]'}
       @{t='p'; v='Attn: [Accounts contact]'}
       @{t='h'; v='ITEMS'}
       @{t='t'; rows=@(
           @('Description','Qty','Unit price (SGD)','Amount (SGD)'),
           @('[Item description]','[1]','[0.00]','[0.00]'),
           @('Subtotal','','','[0.00]'),
           @('GST [rate]%','','','[0.00]'),
           @('Total due','','','[0.00]'))}
       @{t='h'; v='PAYMENT DETAILS'}
       @{t='p'; v='Bank: [Bank name]'}
       @{t='p'; v='Account name: TechNext Pte. Ltd.'}
       @{t='p'; v='Account number: [Number]'}
       @{t='p'; v='SWIFT / BIC: [Code]'}
       @{t='p'; v='Please quote the invoice number with your payment.'}
     )}

  @{ file='mou'; title='MEMORANDUM OF UNDERSTANDING'; kind='MOU'
     purpose='Records an intent to work together before a binding contract exists.'
     blocks=@(
       @{t='f'; k='Date'; v='[DD Month YYYY]'}
       @{t='h'; v='PARTIES'}
       @{t='p'; v="Party A:  $ENTITY (UEN $UEN), $ADDR1, $ADDR2."}
       @{t='p'; v='Party B:  [Legal entity name] ([Registration number]), [Registered address].'}
       @{t='h'; v='PURPOSE'}
       @{t='p'; v='[What the parties intend to explore or do together, in plain terms.]'}
       @{t='h'; v='CLAUSES'}
       @{t='n'; v='Scope of the intended cooperation — [to be completed]'}
       @{t='n'; v='Contributions of each party — [to be completed]'}
       @{t='n'; v='Duration and review points — [to be completed]'}
       @{t='n'; v='Confidentiality — [to be completed]'}
       @{t='n'; v='Status of this memorandum: binding or non-binding — [to be completed]'}
       @{t='n'; v='Governing law — [to be completed]'}
       @{t='sig'; a="$ENTITY"; b='[PARTY B LEGAL NAME]'}
     )}
)

# ---------- markdown output ----------
foreach ($d in $TEMPLATES) {
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.AppendLine("<!-- TechNext document template - $($d.kind) -->")
  [void]$sb.AppendLine("<!-- Blank format. Replace every [bracketed] placeholder. Legal wording must be")
  [void]$sb.AppendLine("     reviewed by qualified counsel before this document is issued. -->")
  [void]$sb.AppendLine()
  [void]$sb.AppendLine("**$ENTITY**  ")
  [void]$sb.AppendLine("$ADDR1, $ADDR2  ")
  [void]$sb.AppendLine("UEN $UEN")
  [void]$sb.AppendLine()
  [void]$sb.AppendLine("---")
  [void]$sb.AppendLine()
  [void]$sb.AppendLine("# $($d.title)")
  [void]$sb.AppendLine()
  $clause = 0
  foreach ($b in $d.blocks) {
    switch ($b.t) {
      'f'  { [void]$sb.AppendLine("**$($b.k):** $($b.v)  ") }
      'h'  { [void]$sb.AppendLine(); [void]$sb.AppendLine("## $($b.v)"); [void]$sb.AppendLine() }
      'p'  { [void]$sb.AppendLine($b.v); [void]$sb.AppendLine() }
      'n'  { $clause++; [void]$sb.AppendLine("$clause. $($b.v)") }
      't'  {
        [void]$sb.AppendLine()
        $hdr = $b.rows[0]
        [void]$sb.AppendLine('| ' + ($hdr -join ' | ') + ' |')
        [void]$sb.AppendLine('|' + (($hdr | ForEach-Object { '---' }) -join '|') + '|')
        foreach ($r in $b.rows[1..($b.rows.Count-1)]) { [void]$sb.AppendLine('| ' + ($r -join ' | ') + ' |') }
        [void]$sb.AppendLine()
      }
      'sig' {
        [void]$sb.AppendLine()
        [void]$sb.AppendLine('## SIGNED')
        [void]$sb.AppendLine()
        [void]$sb.AppendLine("| For and on behalf of $($b.a) | For and on behalf of $($b.b) |")
        [void]$sb.AppendLine('|---|---|')
        [void]$sb.AppendLine('| Signature: ________________________ | Signature: ________________________ |')
        [void]$sb.AppendLine('| Name: [Full name] | Name: [Full name] |')
        [void]$sb.AppendLine('| Title: [Job title] | Title: [Job title] |')
        [void]$sb.AppendLine('| Date: [DD Month YYYY] | Date: [DD Month YYYY] |')
        [void]$sb.AppendLine()
      }
    }
  }
  [void]$sb.AppendLine('---')
  [void]$sb.AppendLine()
  [void]$sb.AppendLine("<small>$FOOTER</small>")
  $path = Join-Path $docs "technext-$($d.file).md"
  [System.IO.File]::WriteAllText($path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
  Write-Output ("  md   technext-{0,-22} {1,5} bytes" -f "$($d.file).md", (Get-Item $path).Length)
}
Write-Output ""
Write-Output "$($TEMPLATES.Count) markdown templates written to docs\"
