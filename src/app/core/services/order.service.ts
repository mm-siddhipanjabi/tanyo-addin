import { HttpClient, HttpHeaders } from '@angular/common/http';
import { Injectable } from '@angular/core';
import { catchError, map, Observable, of } from 'rxjs';
import { TANYO_API_BASE_URL } from '../api-config';
import { OrderRequestPayload } from '../models/order-payload.model';

// Raw shape of the API's own response body on a 2xx response. isError stays
// null whether the order saved or failed a business rule (e.g. a discount
// cap); result.status is this endpoint's actual success/failure flag.
interface OrderApiResponseBody {
  isError: boolean | null;
  result?: { status?: boolean; message?: string; errors?: string[] } | null;
  responseException?: { exceptionMessage?: unknown } | null;
}

export interface OrderApiResponse {
  // The API sends null (not false) on success, and true on failure.
  isError: boolean | null;
  message?: string;
  orderId?: number;
  orderNumber?: string;
}

// Pulls a user-facing message out of whatever shape the server sent. The
// API's own exceptionMessage is usually a plain string, but for a model
// validation failure (400) it's instead an RFC 9110 ProblemDetails object
// with the real text under errors.<field>[], falling back to its title.
function extractExceptionMessage(exceptionMessage: any): string | undefined {
  if (!exceptionMessage) return undefined;
  if (typeof exceptionMessage === 'string') return exceptionMessage;
  const errors = exceptionMessage.errors;
  if (errors && typeof errors === 'object') {
    const messages = Object.values(errors).flat().filter((value): value is string => typeof value === 'string');
    if (messages.length > 0) return messages.join(' ');
  }
  return typeof exceptionMessage.title === 'string' ? exceptionMessage.title : undefined;
}

// Pulls a user-facing message out of whatever shape the server sent, whether
// that's this API's own { responseException: { exceptionMessage } } body or
// a different service's { message } / { Message } / plain-string body.
function extractServerMessage(body: any): string | undefined {
  return (
    extractExceptionMessage(body?.responseException?.exceptionMessage) ||
    body?.message ||
    body?.Message ||
    (typeof body === 'string' ? body : undefined)
  );
}

// The success body's `result` shape isn't pinned down anywhere else in this
// codebase, so this tolerates either the orderId directly or it nested under
// one of its likely key names.
function extractOrderId(result: unknown): number | undefined {
  if (typeof result === 'number') return result;
  if (result && typeof result === 'object') {
    const candidate = (result as Record<string, unknown>)['orderId'] ?? (result as Record<string, unknown>)['OrderId'] ?? (result as Record<string, unknown>)['id'] ?? (result as Record<string, unknown>)['Id'];
    return typeof candidate === 'number' ? candidate : undefined;
  }
  return undefined;
}

// The orderNumber shown to the user (see ORDER_NUMBER_VALUE_CELL) — a
// different field from orderId, which stays hidden and is only used
// internally for the Update call's URL.
function extractOrderNumber(result: unknown): string | undefined {
  if (result && typeof result === 'object') {
    const candidate =
      (result as Record<string, unknown>)['orderNumber'] ?? (result as Record<string, unknown>)['OrderNo'];
    if (typeof candidate === 'string') return candidate;
    if (typeof candidate === 'number') return String(candidate);
  }
  return undefined;
}

// result.errors holds the business-rule failures (e.g. "Item 1: Maximum
// discount allowed is 25.00%."); result.message is a generic one-liner, used
// only when no per-item errors were given.
function extractResultMessage(result: { message?: string; errors?: string[] } | null | undefined): string | undefined {
  if (result?.errors && result.errors.length > 0) return result.errors.join(' ');
  return result?.message;
}

@Injectable({ providedIn: 'root' })
export class OrderService {
  constructor(private readonly http: HttpClient) {}

  // Normalizes both a handled failure (200 OK, result.status: false) and a
  // transport-level one (network error, 4xx/5xx) into the same isError/
  // message shape, so callers only ever need to branch on response.isError.
  createInquiry(loginUserToken: string, payload: OrderRequestPayload): Observable<OrderApiResponse> {
    const headers = new HttpHeaders({ Authorization: `Bearer ${loginUserToken}` });
    return this.http
      .post<OrderApiResponseBody>(`${TANYO_API_BASE_URL}/Order/v3/Import`, payload, { headers })
      .pipe(this.toOrderApiResponse('Failed to create inquiry. Please try again.'));
  }

  // Called instead of createInquiry once the sheet's OrderID cell already
  // holds an orderId, so re-clicking Create Inquiry on the same sheet edits
  // that order rather than creating a duplicate one.
  updateInquiry(loginUserToken: string, orderId: number, payload: OrderRequestPayload): Observable<OrderApiResponse> {
    const headers = new HttpHeaders({ Authorization: `Bearer ${loginUserToken}` });
    return this.http
      .put<OrderApiResponseBody>(`${TANYO_API_BASE_URL}/Order/v3/Update/${orderId}`, payload, { headers })
      .pipe(this.toOrderApiResponse('Failed to update inquiry. Please try again.'));
  }

  private toOrderApiResponse(defaultErrorMessage: string) {
    return (source: Observable<OrderApiResponseBody>): Observable<OrderApiResponse> =>
      source.pipe(
        map((body) => {
          // result.status is this endpoint's own success/failure flag
          // (isError stays null either way on a 2xx response).
          const isError = !body.result?.status;
          return {
            isError,
            message: isError ? (extractResultMessage(body.result) ?? defaultErrorMessage) : undefined,
            orderId: isError ? undefined : extractOrderId(body.result),
            orderNumber: isError ? undefined : extractOrderNumber(body.result),
          };
        }),
        catchError((error) => {
          // error.message (e.g. "Http failure response for .../Order/v3/Create:
          // 409 OK") is Angular's own description of the failed request, not
          // anything meant for a user; only the server's own body, if any, is
          // shown, falling back to a generic message rather than that string.
          const message = extractServerMessage(error?.error) || 'Unable to reach the server. Please try again.';
          return of({ isError: true, message });
        }),
      );
  }
}
