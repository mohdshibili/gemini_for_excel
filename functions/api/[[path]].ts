import { handlePagesApi, type PagesEnv } from '../../server/pages';

export function onRequest(context: { request: Request; env: PagesEnv }) {
  return handlePagesApi(context.request, context.env);
}
