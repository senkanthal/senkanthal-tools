import { Skeleton } from '@/components/ui/skeleton';

export function PaneSkeleton({ tool }: { tool: string }) {
  return (
    <div role="status" className="flex flex-col gap-2">
      <span className="sr-only">Loading pane…</span>
      {tool === 'settings' ? (
        <>
          <Skeleton className="h-4 w-5/6" />
          <Skeleton className="h-4 w-2/3" />
        </>
      ) : tool === 'converter' ? (
        <>
          <Skeleton className="h-4 w-28" />
          <Skeleton className="h-8 w-full" />
          <div className="grid grid-cols-2 gap-2">
            <Skeleton className="h-8" />
            <Skeleton className="h-8" />
          </div>
          <Skeleton className="h-7 w-full" />
          <Skeleton className="h-20 w-full" />
        </>
      ) : (
        <>
          <Skeleton className="h-5 w-28" />
          <Skeleton className="h-24 w-full" />
          <Skeleton className="h-4 w-2/3" />
          <Skeleton className="h-20 w-full" />
          <Skeleton className="h-8 w-28" />
        </>
      )}
    </div>
  );
}
