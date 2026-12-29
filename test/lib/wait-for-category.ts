import isNotFound from './not-found.ts';
import waitFor from './wait-for.ts';

export default function waitForCategory(client: { api: (path: string) => { get: () => Promise<{ id?: string }> } }, id: string): Promise<unknown> {
  return waitFor(`category ${id}`, async () => {
    try {
      const resp = await client.api(`/me/outlook/masterCategories/${encodeURIComponent(id)}`).get();
      return resp && typeof (resp as Record<string, unknown>).id === 'string' ? resp : undefined;
    } catch (error) {
      if (!isNotFound(error)) throw error;
      return undefined;
    }
  });
}
