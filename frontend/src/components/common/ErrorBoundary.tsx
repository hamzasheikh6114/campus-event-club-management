import React from 'react';
import { useRouteError, isRouteErrorResponse, Link } from 'react-router-dom';
import { AlertTriangle, RefreshCw, Home, RotateCcw } from 'lucide-react';
import Button from './Button';

export default function ErrorBoundary() {
  const error = useRouteError();

  let errorMessage = 'An unexpected error occurred.';
  let errorDetails = '';

  if (isRouteErrorResponse(error)) {
    errorMessage = `${error.status} ${error.statusText}`;
    errorDetails = error.data?.message || '';
  } else if (error instanceof Error) {
    errorMessage = error.message;
    errorDetails = error.stack || '';
  }

  const handleResetData = () => {
    try {
      // Clear event/student localStorage keys that might have malformed data
      const keysToRemove = [
        'campus_event_student_state_events',
        'campus_event_student_state_registrations',
        'campus_event_student_state_memberships',
        'campus_event_student_state_notifications',
        'campus_event_student_state_activities',
        'campus_events_state_events',
        'campus_events_state_venue_bookings',
      ];
      keysToRemove.forEach((k) => localStorage.removeItem(k));
    } catch {
      // Ignore
    }
    window.location.reload();
  };

  return (
    <div className="min-h-screen bg-[#0D1426] flex items-center justify-center p-6 text-slate-100">
      <div className="max-w-md w-full bg-[#111C32] border border-[#263650] rounded-2xl p-6 shadow-2xl space-y-5 text-center">
        <div className="w-14 h-14 mx-auto rounded-2xl bg-amber-500/10 border border-amber-500/20 flex items-center justify-center text-amber-400">
          <AlertTriangle size={28} />
        </div>

        <div className="space-y-2">
          <h2 className="text-xl font-bold text-white tracking-tight">Application Notice</h2>
          <p className="text-sm text-slate-300">
            {errorMessage}
          </p>
        </div>

        {errorDetails && (
          <div className="p-3 rounded-xl bg-[#0D1426] border border-[#263650] text-left overflow-auto max-h-36 text-xs text-slate-400 font-mono">
            {errorDetails}
          </div>
        )}

        <div className="flex flex-col sm:flex-row gap-3 pt-2">
          <Button
            variant="primary"
            className="flex-1 justify-center"
            leftIcon={<RefreshCw size={15} />}
            onClick={() => window.location.reload()}
          >
            Refresh Page
          </Button>

          <Button
            variant="outline"
            className="flex-1 justify-center border-[#263650] text-slate-300 hover:text-white"
            leftIcon={<RotateCcw size={15} />}
            onClick={handleResetData}
          >
            Reset Mock Cache
          </Button>
        </div>

        <div>
          <Link
            to="/"
            className="inline-flex items-center gap-1.5 text-xs text-indigo-400 hover:text-indigo-300 font-semibold"
          >
            <Home size={13} />
            Back to Home
          </Link>
        </div>
      </div>
    </div>
  );
}
