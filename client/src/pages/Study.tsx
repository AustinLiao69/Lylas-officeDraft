import { useState, useEffect, useRef } from "react";
import { useQuery, useMutation, useQueryClient } from "@tanstack/react-query";
import { Button } from "@/components/ui/button";
import { Card, CardContent } from "@/components/ui/card";
import { FlashCard } from "@/components/FlashCard";
import { ProgressBar } from "@/components/ProgressBar";
import { WrongAnswersPanel } from "@/components/WrongAnswersPanel";
import { CheckCircle2, XCircle, ArrowRight, Home, RotateCcw, Brain } from "lucide-react";
import { Link, useLocation } from "wouter";
import { type Flashcard } from "@shared/schema";
import { apiRequest } from "@/lib/queryClient";
import { useToast } from "@/hooks/use-toast";
import { isUnauthorizedError } from "@/lib/authUtils";

interface WrongAnswerWithCard {
  id: string;
  flashcardId: string;
  markedAt: string;
  flashcard: Flashcard;
}

export default function Study() {
  const [location, setLocation] = useLocation();
  const [currentIndex, setCurrentIndex] = useState(0);
  const [shuffledCards, setShuffledCards] = useState<Flashcard[]>([]);
  const [sessionWrongCount, setSessionWrongCount] = useState(0);
  const [isSessionComplete, setIsSessionComplete] = useState(false);
  const flashCardRef = useRef<{ resetFlip: () => void }>(null);
  const queryClient = useQueryClient();
  const { toast } = useToast();

  const isWrongMode = location === "/study/wrong";

  // Get deckId from query parameters
  const urlParams = new URLSearchParams(window.location.search);
  const deckId = urlParams.get('deckId');

  const { data: flashcards, isLoading } = useQuery<Flashcard[]>({
    queryKey: ["/api/flashcards"],
  });

  const { data: wrongAnswers = [] } = useQuery<WrongAnswerWithCard[]>({
    queryKey: ["/api/wrong-answers"],
  });

  const markWrongMutation = useMutation({
    mutationFn: async (flashcardId: string) => {
      return await apiRequest("POST", "/api/wrong-answers", { flashcardId });
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ["/api/wrong-answers"] });
    },
    onError: (error) => {
      if (isUnauthorizedError(error as Error)) {
        toast({
          title: "未授權",
          description: "您已登出，正在重新登入...",
          variant: "destructive",
        });
        setTimeout(() => {
          window.location.href = "/api/login";
        }, 500);
      }
    },
  });

  const deleteWrongAnswerMutation = useMutation({
    mutationFn: async (flashcardId: string) => {
      console.log('[Study] Calling DELETE /api/wrong-answers/' + flashcardId);
      const result = await apiRequest("DELETE", `/api/wrong-answers/${flashcardId}`);
      console.log('[Study] DELETE success:', result);
      return result;
    },
    onSuccess: () => {
      console.log('[Study] Wrong answer deleted successfully, invalidating queries');
      queryClient.invalidateQueries({ queryKey: ["/api/wrong-answers"] });
    },
    onError: (error) => {
      console.error('[Study] Failed to delete wrong answer:', error);
      if (isUnauthorizedError(error as Error)) {
        toast({
          title: "未授權",
          description: "您已登出，正在重新登入...",
          variant: "destructive",
        });
        setTimeout(() => {
          window.location.href = "/api/login";
        }, 500);
      }
    },
  });

  const clearWrongAnswersMutation = useMutation({
    mutationFn: async () => {
      return await apiRequest("DELETE", "/api/wrong-answers");
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ["/api/wrong-answers"] });
      toast({
        title: "已清除",
        description: "所有答錯記錄已清除",
      });
    },
    onError: (error) => {
      if (isUnauthorizedError(error as Error)) {
        toast({
          title: "未授權",
          description: "您已登出，正在重新登入...",
          variant: "destructive",
        });
        setTimeout(() => {
          window.location.href = "/api/login";
        }, 500);
      }
    },
  });

  useEffect(() => {
    if (isWrongMode) {
      // Wrong mode: only show wrong answers
      if (wrongAnswers.length > 0) {
        const wrongCards = wrongAnswers.map((wa) => wa.flashcard);
        const shuffled = [...wrongCards].sort(() => Math.random() - 0.5);
        setShuffledCards(shuffled);
        setCurrentIndex(0);
        setIsSessionComplete(false);
      } else {
        setShuffledCards([]);
      }
    } else {
      // Normal mode: show flashcards (filtered by deck if deckId is present)
      if (flashcards && flashcards.length > 0) {
        let cardsToStudy = flashcards;

        // Filter by deck if deckId is specified
        if (deckId) {
          cardsToStudy = flashcards.filter(fc => fc.deckId === deckId);
        }

        if (cardsToStudy.length === 0) {
          // Deck filter resulted in no cards
          setShuffledCards([]);
        } else {
          const shuffled = [...cardsToStudy].sort(() => Math.random() - 0.5);
          setShuffledCards(shuffled);
          setCurrentIndex(0);
          setIsSessionComplete(false);
        }
      } else {
        setShuffledCards([]);
      }
    }
  }, [flashcards, wrongAnswers, isWrongMode, deckId]);

  if (isLoading) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-background">
        <div className="animate-pulse text-muted-foreground">載入中...</div>
      </div>
    );
  }

  if (isWrongMode && wrongAnswers.length === 0) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-background">
        <Card className="max-w-md">
          <CardContent className="p-8 text-center space-y-4">
            <CheckCircle2 className="w-16 h-16 mx-auto text-primary" />
            <p className="text-lg font-medium">太棒了！沒有答錯的題目</p>
            <p className="text-muted-foreground">繼續保持</p>
            <Link href="/">
              <Button data-testid="button-home">返回首頁</Button>
            </Link>
          </CardContent>
        </Card>
      </div>
    );
  }

  if (!isWrongMode && (!flashcards || flashcards.length === 0)) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-background">
        <Card className="max-w-md">
          <CardContent className="p-8 text-center space-y-4">
            <p className="text-muted-foreground">尚未匯入任何卡片</p>
            <Link href="/import">
              <Button data-testid="button-import">前往匯入</Button>
            </Link>
          </CardContent>
        </Card>
      </div>
    );
  }

  if (shuffledCards.length === 0) {
    // Check if this is due to deck filter or actual empty state
    if (isLoading) {
      return (
        <div className="min-h-screen flex items-center justify-center bg-background">
          <div className="animate-pulse text-muted-foreground">準備卡片中...</div>
        </div>
      );
    }

    // No cards after filtering
    return (
      <div className="min-h-screen flex items-center justify-center bg-background">
        <Card className="max-w-md">
          <CardContent className="p-8 text-center space-y-4">
            <p className="text-muted-foreground">
              {deckId ? "此卡片組沒有任何卡片" : "沒有可用的卡片"}
            </p>
            <Link href="/">
              <Button data-testid="button-home">返回首頁</Button>
            </Link>
          </CardContent>
        </Card>
      </div>
    );
  }

  const currentCard = shuffledCards[currentIndex];
  const totalCards = shuffledCards.length;
  const completedCount = currentIndex;

  const handleCorrect = () => {
    // If in wrong mode and user got it correct, remove from wrong answers
    if (isWrongMode && currentCard) {
      console.log('[Study] Deleting wrong answer for flashcard:', currentCard.id);
      deleteWrongAnswerMutation.mutate(currentCard.id);
    }

    // Reset flip before moving to next card
    if (flashCardRef.current) {
      flashCardRef.current.resetFlip();
    }

    setTimeout(() => {
      if (currentIndex < totalCards - 1) {
        setCurrentIndex(currentIndex + 1);
      } else {
        setIsSessionComplete(true);
      }
    }, 300);
  };

  const handleWrong = () => {
    if (currentCard && !isWrongMode) {
      markWrongMutation.mutate(currentCard.id);
      setSessionWrongCount(sessionWrongCount + 1);
    }

    if (isWrongMode) {
      // In wrong mode, reset the card flip for re-learning (no advancement)
      if (flashCardRef.current) {
        flashCardRef.current.resetFlip();
      }
      return;
    } else {
      // In normal mode, reset flip and advance to next card
      if (flashCardRef.current) {
        flashCardRef.current.resetFlip();
      }

      setTimeout(() => {
        if (currentIndex < totalCards - 1) {
          setCurrentIndex(currentIndex + 1);
        } else {
          setIsSessionComplete(true);
        }
      }, 300);
    }
  };

  const handleSkip = () => {
    // Reset flip before moving to next card
    if (flashCardRef.current) {
      flashCardRef.current.resetFlip();
    }

    setTimeout(() => {
      if (currentIndex < totalCards - 1) {
        setCurrentIndex(currentIndex + 1);
      }
    }, 300);
  };

  const handleRestart = () => {
    if (isWrongMode) {
      const wrongCards = wrongAnswers.map((wa) => wa.flashcard);
      const shuffled = [...wrongCards].sort(() => Math.random() - 0.5);
      setShuffledCards(shuffled);
    } else {
      const shuffled = [...(flashcards || [])].sort(() => Math.random() - 0.5);
      setShuffledCards(shuffled);
    }
    setCurrentIndex(0);
    setSessionWrongCount(0);
    setIsSessionComplete(false);
  };

  const handleReviewWrong = (flashcardId: string) => {
    const cardIndex = shuffledCards.findIndex((c) => c.id === flashcardId);
    if (cardIndex !== -1) {
      setCurrentIndex(cardIndex);
      setIsSessionComplete(false);
    }
  };

  if (isSessionComplete) {
    const accuracy =
      totalCards > 0
        ? Math.round(((totalCards - sessionWrongCount) / totalCards) * 100)
        : 0;

    return (
      <div className="min-h-screen bg-background">
        <ProgressBar
          current={totalCards}
          total={totalCards}
          wrongCount={sessionWrongCount}
        />

        <div className="pt-24 pb-12 px-4">
          <div className="max-w-2xl mx-auto text-center space-y-8">
            <div className="space-y-4">
              <div className="flex justify-center">
                <CheckCircle2 className="w-20 h-20 text-primary" />
              </div>
              <h1 className="text-4xl font-bold text-foreground">學習完成！</h1>
              <p className="text-lg text-muted-foreground">
                {isWrongMode ? "恭喜完成錯題複習" : "恭喜完成這回合的學習"}
              </p>
            </div>

            <Card>
              <CardContent className="p-8 space-y-6">
                <div className="grid grid-cols-2 gap-6">
                  <div className="space-y-2">
                    <p className="text-sm font-mono uppercase tracking-wide text-muted-foreground">
                      學習卡片
                    </p>
                    <p className="text-3xl font-bold text-foreground" data-testid="text-total-cards">
                      {totalCards}
                    </p>
                  </div>
                  <div className="space-y-2">
                    <p className="text-sm font-mono uppercase tracking-wide text-muted-foreground">
                      答對率
                    </p>
                    <p className="text-3xl font-bold text-primary" data-testid="text-accuracy">
                      {accuracy}%
                    </p>
                  </div>
                </div>

                {sessionWrongCount > 0 && !isWrongMode && (
                  <div className="p-4 bg-destructive/10 rounded-lg">
                    <p className="text-sm text-destructive font-medium">
                      本次答錯 {sessionWrongCount} 題，可以在答錯題目列表中重新學習
                    </p>
                  </div>
                )}

                <div className="space-y-3 pt-4">
                  <Button
                    onClick={handleRestart}
                    size="lg"
                    className="w-full"
                    data-testid="button-restart"
                  >
                    <RotateCcw className="w-5 h-5 mr-2" />
                    重新開始學習
                  </Button>

                  {!isWrongMode && wrongAnswers.length > 0 && (
                    <div className="flex justify-center">
                      <WrongAnswersPanel
                        wrongAnswers={wrongAnswers}
                        onClearAll={() => clearWrongAnswersMutation.mutate()}
                        onReview={handleReviewWrong}
                      />
                    </div>
                  )}

                  <Link href="/">
                    <Button variant="outline" size="lg" className="w-full" data-testid="button-home">
                      <Home className="w-5 h-5 mr-2" />
                      返回首頁
                    </Button>
                  </Link>
                </div>
              </CardContent>
            </Card>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-background">
      <ProgressBar
        current={completedCount}
        total={totalCards}
        wrongCount={sessionWrongCount}
      />

      {/* Fixed exit button */}
      <div className="fixed top-6 left-4 z-50 md:top-4">
        <Link href="/">
          <Button variant="ghost" size="sm" data-testid="button-exit">
            <Home className="w-4 h-4 mr-2" />
            離開
          </Button>
        </Link>
      </div>

      <div className="pt-24 pb-12 px-4">
        <div className="max-w-4xl mx-auto space-y-8">
          <div className="flex justify-between items-center">
            <div></div>

            {isWrongMode && (
              <div className="flex items-center gap-2 px-4 py-2 bg-destructive/10 rounded-lg">
                <Brain className="w-4 h-4 text-destructive" />
                <span className="text-sm font-medium text-destructive">錯題練習模式</span>
              </div>
            )}

            {!isWrongMode && wrongAnswers.length > 0 && (
              <WrongAnswersPanel
                wrongAnswers={wrongAnswers}
                onClearAll={() => clearWrongAnswersMutation.mutate()}
                onReview={handleReviewWrong}
              />
            )}
          </div>

          <FlashCard
            ref={flashCardRef}
            flashcard={currentCard}
            showHint={currentIndex === 0}
          />

          <div className="flex flex-wrap gap-4 justify-center">
            <Button
              onClick={handleCorrect}
              size="lg"
              className="px-8 min-w-40"
              data-testid="button-correct"
            >
              <CheckCircle2 className="w-5 h-5 mr-2" />
              答對了
            </Button>

            <Button
              onClick={handleWrong}
              variant="destructive"
              size="lg"
              className="px-8 min-w-40"
              data-testid="button-wrong"
            >
              <XCircle className="w-5 h-5 mr-2" />
              答錯了
            </Button>

            {currentIndex < totalCards - 1 && (
              <Button
                onClick={handleSkip}
                variant="outline"
                size="lg"
                data-testid="button-skip"
              >
                <ArrowRight className="w-5 h-5 mr-2" />
                跳過
              </Button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}