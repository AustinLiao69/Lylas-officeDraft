import { Progress } from "@/components/ui/progress";

interface ProgressBarProps {
  current: number;
  total: number;
  wrongCount: number;
}

export function ProgressBar({ current, total, wrongCount }: ProgressBarProps) {
  const percentage = total > 0 ? (current / total) * 100 : 0;

  return (
    <div className="fixed top-0 left-0 right-0 bg-background border-b border-border z-50">
      <div className="max-w-4xl mx-auto px-4 py-4">
        <div className="flex items-center justify-between mb-2">
          <div className="font-mono text-xs tracking-wide text-muted-foreground uppercase">
            進度
          </div>
          <div className="flex items-center gap-4 text-sm">
            <span className="font-medium" data-testid="text-progress">
              {current} / {total} 張卡片
            </span>
            {wrongCount > 0 && (
              <span className="text-destructive font-medium" data-testid="text-wrong-count">
                答錯 {wrongCount} 題
              </span>
            )}
          </div>
        </div>
        <Progress value={percentage} className="h-2" data-testid="progress-bar" />
      </div>
    </div>
  );
}
