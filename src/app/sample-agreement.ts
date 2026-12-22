/**
 * The 96-page agreement on the landing page: invented for this site, not anyone's contract. Fourteen sections of seven
 * pages, with twelve changes. Drawn straight onto canvases, so the landing page loads no document and no compare engine.
 */
import type { ChangeKind } from './changes';
import { PAPER_INK } from './room-paint';

export interface SampleChange { page: number; kind: Exclude<ChangeKind, 'formatting'>; name: string; before: string; changed: string; after: string }
export const SAMPLE_PAGES = 96;
const PER_SECTION = 7;

export const SAMPLE_CHANGES: SampleChange[] = [
  { page: 4, kind: "inserted", name: "What counts as control", before: "“Affiliate” means any entity that directly or indirectly controls, is controlled by, or is under common control with a party", changed: ", where “control” means owning more than 50% of the voting interests of the entity", after: "." },
  { page: 11, kind: "deleted", name: "Standard of care", before: "The Provider will perform the Services ", changed: "in a professional and workmanlike manner and ", after: "in accordance with each Statement of Work." },
  { page: 32, kind: "inserted", name: "Fee increases", before: "The Client will pay the fees set out in Schedule A", changed: ", as amended by the Provider from time to time", after: ". Expenses are charged at cost." },
  { page: 34, kind: "deleted", name: "Disputed invoices", before: "The Client will pay each ", changed: "undisputed ", after: "invoice within thirty days after receiving it, by electronic transfer to the account the Provider names." },
  { page: 38, kind: "deleted", name: "Approval before payment", before: "The final instalment is due ", changed: "once the Client has accepted the Deliverables and ", after: "when the Provider issues its last invoice." },
  { page: 45, kind: "deleted", name: "Marked as confidential", before: "“Confidential Information” means all non-public information disclosed by one party to the other ", changed: "in writing and marked as confidential", after: ", whether before or after the Effective Date." },
  { page: 52, kind: "inserted", name: "Provider’s own materials", before: "On payment in full, the Client will own the Deliverables", changed: ", other than the Provider’s tools, templates and know-how", after: "." },
  { page: 59, kind: "deleted", name: "Warranty period", before: "The Deliverables will conform to the Statement of Work ", changed: "for twelve months after delivery", after: ", and the Provider will correct any that do not." },
  { page: 66, kind: "inserted", name: "Costs covered", before: "Each party will reimburse the other for the ", changed: "reasonable and documented ", after: "costs of defending a claim covered by this section." },
  { page: 73, kind: "inserted", name: "Cap on liability", before: "Each party’s total liability under this Agreement is limited to the fees paid", changed: " in the three months before the claim arose", after: "." },
  { page: 80, kind: "inserted", name: "Automatic renewal", before: "This Agreement continues for one year", changed: " and then renews for further one-year terms unless either party gives ninety days’ notice", after: "." },
  { page: 94, kind: "moved", name: "Assignment", before: "", changed: "Neither party may assign this Agreement without the other party’s written consent.", after: "" },
];
const byPage = new Map(SAMPLE_CHANGES.map((change) => [change.page, change]));

const SECTIONS = [
  "Definitions",
  "Services",
  "Client duties",
  "Change control",
  "Fees",
  "Payment",
  "Confidentiality",
  "Intellectual property",
  "Warranties",
  "Indemnity",
  "Liability",
  "Term and termination",
  "Notices",
  "General"
];

const CLAUSES = [
  [
    "Words defined in this section have the same meaning everywhere in this Agreement, including its schedules and every Statement of Work.",
    "“Business Day” means a day other than a Saturday, a Sunday or a public holiday in Toronto, Ontario.",
    "“Deliverables” means the documents, software and other materials that the Provider delivers to the Client under a Statement of Work.",
    "“Effective Date” means the date on which the last of the parties signs this Agreement.",
    "“Statement of Work” means a document in the form of Schedule B, signed by both parties, that describes the Services and Deliverables.",
    "Headings are for convenience only and do not affect how this Agreement is read. The singular includes the plural."
  ],
  [
    "The Provider will assign people with the training and experience the work calls for, and will replace anyone the Client reasonably asks it to replace.",
    "The Provider decides how the Services are performed, and will follow the Client’s site and security rules while on its premises.",
    "The Provider may use subcontractors, and remains responsible for their work as if it were its own.",
    "The Provider will report on progress each week, in the form set out in the Statement of Work.",
    "If a Deliverable does not meet its specification, the Provider will correct it and deliver it again without delay.",
    "The Provider will tell the Client promptly about anything likely to delay the Services or affect their cost."
  ],
  [
    "The Client will give the Provider access to the people, information and systems that the Provider reasonably needs to perform the Services.",
    "The Client will name one person with authority to give instructions and approvals on its behalf.",
    "The Client will review each Deliverable within ten Business Days after receiving it, and will accept it or explain what is missing.",
    "If the Client does not respond in that time, the Deliverable is treated as accepted.",
    "The Provider is not in breach for a delay caused by the Client, so long as it gives prompt written notice of the delay.",
    "The Client is responsible for the accuracy of the information it supplies."
  ],
  [
    "Either party may ask to change a Statement of Work by describing the change in writing.",
    "The Provider will answer a request within five Business Days, and will set out its effect on the fees and the schedule.",
    "A change binds the parties only when both of them have signed it.",
    "Until then, the Provider will keep working to the existing scope, unless the Client asks it to stop.",
    "A change to one Statement of Work does not affect any other.",
    "The Provider may charge for time spent assessing a large request, if the Client agrees to that charge first."
  ],
  [
    "All amounts are stated in Canadian dollars and do not include sales tax, which the Client will pay in addition to the fees.",
    "The Provider will keep complete records of the time it spends and the expenses it charges.",
    "Expenses above $500 need the Client’s approval before they are incurred.",
    "Travel is charged at cost, by the most economical class reasonably available.",
    "The Client may ask for copies of the records behind any invoice within one year after receiving it.",
    "No fee is payable for work done outside the scope of a signed Statement of Work."
  ],
  [
    "The Provider will issue its invoices monthly, and each one will describe the Services it covers.",
    "The Client may withhold an amount it disputes in good faith, and will pay the rest of the invoice on time.",
    "The parties will try to settle a disputed amount within twenty Business Days after the Client raises it.",
    "An amount that is not paid when due bears interest at 1% per month, compounded monthly, which is 12.68% per year.",
    "The Provider may suspend the Services if an undisputed amount is more than sixty days late.",
    "Payment of an invoice does not mean that the Client has accepted the work it covers."
  ],
  [
    "Each party will protect the other party’s Confidential Information with at least the care it uses to protect its own.",
    "A party may share Confidential Information only with those who need it to perform this Agreement and who are bound to protect it.",
    "These duties do not apply to information that is public, that was already known, or that was received from someone free to disclose it.",
    "If a law requires disclosure, the receiving party will give notice first where it can, and will disclose only what the law requires.",
    "On request, a party will return or destroy the other party’s Confidential Information and confirm in writing that it has done so.",
    "These duties continue for five years after this Agreement ends."
  ],
  [
    "Each party keeps the rights it held before this Agreement. Nothing here transfers them unless this Agreement says so.",
    "The Client may use the Deliverables for its own business, and may let its contractors use them for the same purpose.",
    "The Provider will obtain from its people the assignments and waivers of moral rights that this section requires.",
    "The Provider will list any open source software in a Deliverable, together with its licence.",
    "The Provider will sign any further document the Client reasonably needs to record its ownership.",
    "The Client will not remove a copyright notice from any Deliverable."
  ],
  [
    "Each party has the power to enter into this Agreement and to perform it, and doing so does not breach any other agreement that binds it.",
    "The Provider holds the licences and permits it needs to perform the Services.",
    "The Deliverables will not infringe the intellectual property rights of anyone else.",
    "The Provider will use current tools to check each Deliverable for harmful code before delivering it.",
    "This warranty does not cover a defect caused by a change that the Client made to a Deliverable.",
    "Except as stated in this Agreement, neither party gives any other warranty or condition."
  ],
  [
    "The Provider will defend the Client against a claim that a Deliverable infringes someone else’s intellectual property rights.",
    "The Client will defend the Provider against a claim arising from materials that the Client supplied.",
    "A party seeking to be indemnified will give prompt notice of the claim and will let the other party control the defence.",
    "Neither party will settle a claim in a way that binds the other without that party’s written consent.",
    "If a claim is made, the Provider may replace the Deliverable or change it so that it no longer infringes.",
    "The indemnified party will help with the defence, at the other party’s expense."
  ],
  [
    "Neither party is liable to the other for indirect or consequential loss, or for loss of profit or of data.",
    "These limits do not apply to a party’s duty to indemnify, to a breach of confidence, or to its fraud or wilful misconduct.",
    "The limits apply whether the claim is in contract, in tort or on any other basis.",
    "Each party will take reasonable steps to reduce its own loss.",
    "The parties have set the fees on the footing that these limits apply.",
    "A claim must be started within two years after the party making it first learned of it."
  ],
  [
    "Either party may end this Agreement if the other commits a material breach and does not cure it within thirty days after written notice.",
    "The Client may end a Statement of Work for any reason on sixty days’ written notice.",
    "When this Agreement ends, the Client will pay for the Services performed up to that date.",
    "The Provider will hand over all work in progress, and will help move the Services to a new provider.",
    "A party may end this Agreement at once if the other becomes insolvent or stops carrying on business.",
    "The sections on confidentiality, intellectual property and liability continue after this Agreement ends."
  ],
  [
    "A notice under this Agreement must be in writing and delivered by hand, by courier or by email.",
    "A notice takes effect on the Business Day it is delivered, or on the next one if it arrives after 5:00 p.m.",
    "Each party may change its address for notices by giving notice to the other.",
    "A notice that starts a legal proceeding may not be given by email.",
    "A notice sent by email takes effect only if no delivery failure message is received.",
    "Routine communications about the Services may be sent in any form the parties find convenient."
  ],
  [
    "This Agreement is governed by the laws of Ontario and the federal laws of Canada that apply there.",
    "The parties will first try to settle any dispute by discussion between senior people who were not involved in the work.",
    "If part of this Agreement is found to be unenforceable, the rest continues to apply as if that part had been removed.",
    "A party waives a right only by saying so in writing, and only for the occasion described in that writing.",
    "This Agreement and its schedules are the whole agreement between the parties on this subject.",
    "The parties may sign this Agreement electronically and in any number of copies."
  ]
];

/** The sentence before and after, as the panel tells it. */
export function wasAndNow(change: SampleChange): { was: string; now: string } {
  if (change.kind === 'moved') return { was: 'Section 14.2, after the governing law clause.', now: 'Section 14.5, before the signatures.' };
  const words = change.before.split(' ');
  const lead = (words.length > 8 ? '… ' : '') + words.slice(-8).join(' ');
  const rest = change.after.split(' ');
  const tail = rest.slice(0, 7).join(' ') + (rest.length > 7 ? ' …' : '');
  return { was: lead + (change.kind === 'inserted' ? '' : change.changed) + tail, now: lead + (change.kind === 'deleted' ? '' : change.changed) + tail };
}

type Run = [text: string, mark: SampleChange['kind'] | undefined];
function bodyOf(page: number): Array<{ heading: string } | { runs: Run[]; change?: SampleChange }> {
  const section = Math.floor((page - 1) / PER_SECTION);
  const change = byPage.get(page);
  const out: ReturnType<typeof bodyOf> = [];
  if ((page - 1) % PER_SECTION === 0 || change) out.push({ heading: `${section + 1}. ${SECTIONS[section]}` });
  for (let i = 0; i < 6; i++) {
    if (change && i === 1) out.push({ runs: [], change });
    out.push({ runs: [[CLAUSES[section]![(page * 2 + i) % 6]!, undefined]] });
  }
  return out;
}

const KIND = { inserted: 'ins', deleted: 'del', moved: 'mov' } as const;
export function paintSample(canvas: HTMLCanvasElement, page: number, how: { marked: boolean; sharp: boolean }): void {
  const width = how.sharp ? 1100 : 280;
  const unit = width / 420;
  const style = getComputedStyle(document.documentElement);
  const type = style.getPropertyValue('--rl-type').trim();
  canvas.width = width;
  canvas.height = Math.round(width * 1.2952);
  const pen = canvas.getContext('2d')!;
  pen.scale(unit, unit);
  pen.fillStyle = style.getPropertyValue('--rl-sheet').trim();
  pen.fillRect(0, 0, 420, 544);
  const [left, right, foot] = [50, 370, 492];
  const face = 'px "Source Serif 4", Georgia, serif';
  let y = 66;
  const write = (runs: Run[]): void => {
    let x = left;
    for (const [text, mark] of runs) {
      for (const word of text.split(/(?<= )/)) {
        const w = pen.measureText(word).width;
        if (x + pen.measureText(word.trimEnd()).width > right) {
          x = left;
          y += 20.5;
        }
        if (y > foot) return;
        if (mark) {
          pen.fillStyle = PAPER_INK[KIND[mark]];
          // Seen from across the room; close up a change is lines, as in a redline.
          if (!how.sharp) {
            pen.globalAlpha = 0.34;
            pen.fillRect(x - 1, y - 14, w + 1, 19.5);
            pen.globalAlpha = 1;
          }
          pen.fillRect(x, y + (mark === 'deleted' ? -4.5 : 2.5), w, 1);
          if (mark !== 'deleted') pen.fillRect(x, y + 5, w, 0.9);
        } else pen.fillStyle = type;
        pen.fillText(word, x, y);
        x += w;
      }
    }
    y += 33;
  };
  for (const block of bodyOf(page)) {
    if (y > foot) break;
    if ('heading' in block) {
      pen.font = `600 17${face}`;
      pen.fillStyle = type;
      pen.fillText(block.heading, left, y);
      y += 30;
      continue;
    }
    pen.font = `400 14${face}`;
    const change = block.change;
    write(change ? [[change.before, undefined], how.marked ? [change.changed, change.kind] : [change.kind === 'deleted' ? '' : change.changed, undefined], [change.after, undefined]] : block.runs);
  }
  pen.font = `400 11${face}`;
  pen.fillStyle = '#6B6C74';
  pen.textAlign = 'center';
  pen.fillText(String(page), 210, 522);
  pen.textAlign = 'left';
}
