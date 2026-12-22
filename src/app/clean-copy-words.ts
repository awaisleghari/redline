/** What a lawyer is told about the clean copy: what was taken out, and what is still in it. */
import type { ScrubDocxReport } from '../producer/scrub-docx';

const some = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;

export function cleanCopyWords(report: ScrubDocxReport): string {
  const did = [
    report.trackedChangesRemoved ? `accepted ${some(report.trackedChangesRemoved, 'tracked change')}` : '',
    report.commentsRemoved ? `removed ${some(report.commentsRemoved, 'comment')}` : '',
    report.propertiesCleared || report.customPropertiesRemoved ? 'removed the author, company and other file details' : '',
    report.rsidsRemoved ? 'removed the traces of editing sessions' : '',
    report.customXmlStoresRemoved || report.thumbnailRemoved ? 'removed data kept beside the text' : '',
    report.hiddenTextRunsRemoved ? `removed ${some(report.hiddenTextRunsRemoved, 'piece')} of hidden text` : '',
  ].filter(Boolean);
  const list = did.length > 1 ? `${did.slice(0, -1).join(', ')} and ${did.at(-1)}` : did[0];
  const left = report.hiddenTextRunsFound - report.hiddenTextRunsRemoved;
  return [
    list ? `The clean copy is ready: ${list}. ${report.trackedChangesRemoved ? 'The rest of the wording is' : 'The visible words are'} unchanged.` : 'The clean copy is ready. No hidden data was found in the file.',
    left > 0 ? `${some(left, 'piece')} of hidden text ${left === 1 ? 'is' : 'are'} still in it: turn on “Also remove hidden text” to take ${left === 1 ? 'it' : 'them'} out.` : '',
  ].filter(Boolean).join(' ');
}
