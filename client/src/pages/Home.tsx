import { useQuery } from "@tanstack/react-query";
import { Button } from "@/components/ui/button";
import { Card, CardContent } from "@/components/ui/card";
import { BookOpen, Upload, Sparkles } from "lucide-react";
import { Link } from "wouter";
import { type Flashcard } from "@shared/schema";

export default function Home() {
  const { data: flashcards, isLoading } = useQuery<Flashcard[]>({
    queryKey: ["/api/flashcards"],
  });

  const cardCount = flashcards?.length || 0;

  if (isLoading) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-background">
        <div className="animate-pulse text-muted-foreground">載入中...</div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-background">
      <div className="max-w-4xl mx-auto px-4 py-16">
        <div className="text-center space-y-8">
          <div className="space-y-4">
            <div className="flex items-center justify-center">
              <Sparkles className="w-12 h-12 text-primary" />
            </div>
            <h1 className="text-4xl md:text-5xl font-bold text-foreground">
              單字卡學習
            </h1>
            <p className="text-lg text-muted-foreground max-w-2xl mx-auto">
              透過翻卡學習，有效記憶單字。支援Excel批次匯入和錯題追蹤功能。
            </p>
          </div>

          {cardCount > 0 ? (
            <Card className="max-w-md mx-auto">
              <CardContent className="p-8 space-y-6">
                <div className="space-y-2">
                  <p className="text-sm font-medium text-muted-foreground uppercase tracking-wide font-mono">
                    準備開始學習
                  </p>
                  <p className="text-3xl font-bold text-foreground" data-testid="text-card-count">
                    {cardCount} 張卡片
                  </p>
                </div>

                <div className="space-y-3">
                  <Link href="/study">
                    <Button size="lg" className="w-full" data-testid="button-start-study">
                      <BookOpen className="w-5 h-5 mr-2" />
                      開始學習
                    </Button>
                  </Link>

                  <Link href="/import">
                    <Button
                      variant="outline"
                      size="lg"
                      className="w-full"
                      data-testid="button-import-more"
                    >
                      <Upload className="w-5 h-5 mr-2" />
                      匯入更多卡片
                    </Button>
                  </Link>
                </div>
              </CardContent>
            </Card>
          ) : (
            <Card className="max-w-md mx-auto">
              <CardContent className="p-8 space-y-6 text-center">
                <div className="space-y-2">
                  <Upload className="w-16 h-16 mx-auto text-muted-foreground opacity-50" />
                  <p className="text-muted-foreground">
                    尚未匯入任何卡片
                  </p>
                </div>

                <Link href="/import">
                  <Button size="lg" className="w-full" data-testid="button-import-first">
                    <Upload className="w-5 h-5 mr-2" />
                    匯入第一組卡片
                  </Button>
                </Link>
              </CardContent>
            </Card>
          )}
        </div>
      </div>
    </div>
  );
}
