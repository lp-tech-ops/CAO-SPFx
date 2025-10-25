import * as React from 'react';

type LoadingContextValue = {
  start: (message?: string) => void;
  stop: () => void;
  active: boolean;
  message?: string | null;
};

const LoadingContext = React.createContext<LoadingContextValue | undefined>(undefined);

export const LoadingProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [count, setCount] = React.useState(0);
  const [message, setMessage] = React.useState<string | null>(null);

  const start = React.useCallback((msg?: string) => {
    setMessage(prev => msg ?? prev ?? null);
    setCount(c => c + 1);
  }, []);

  const stop = React.useCallback(() => {
    setCount(c => Math.max(0, c - 1));
    // do not clear message immediately; keep last message until fully idle
  }, []);

  const active = count > 0;

  // Clear message when fully idle
  React.useEffect(() => {
    if (!active) setMessage(null);
  }, [active]);

  const value: LoadingContextValue = React.useMemo(() => ({ start, stop, active, message }), [start, stop, active, message]);

  return <LoadingContext.Provider value={value}>{children}</LoadingContext.Provider>;
};

export const useLoading = (): LoadingContextValue => {
  const ctx = React.useContext(LoadingContext);
  if (!ctx) throw new Error('useLoading must be used within LoadingProvider');
  return ctx;
};
