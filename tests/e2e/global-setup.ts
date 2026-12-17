/** The browser tests include the PDF step, so they need the converter container running (Docker). */
import { startContainer, stopContainer } from '../pdf/container';

export default async function globalSetup(): Promise<() => void> {
  if (process.env.REDLINE_SKIP_CONTAINER === '1') {
    return () => {};
  }
  await startContainer();
  return () => stopContainer();
}
