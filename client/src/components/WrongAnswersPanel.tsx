import { Button } from "@/components/ui/button";
import {
  Sheet,
  SheetContent,
  SheetDescription,
  SheetHeader,
  SheetTitle,
  SheetTrigger,
} from "@/components/ui/sheet";
import { Card, CardContent } from "@/components/ui/card";
import { AlertCircle, Trash2 } from "lucide-react";
import { type Flashcard } from "@shared/schema";

interface WrongAnswerWithCard {
  id: string;
  flashcardId: string;
  markedAt: string;
  flashcard: Flashcard;
}

interface WrongAnswersPanelProps {
  wrongAnswers: WrongAnswerWithCard[];
  onClearAll: () => void;
  onReview: (flashcardId: string) => void;
}

export function WrongAnswersPanel({
  wrongAnswers,
  onClearAll,
  onReview,
}: WrongAnswersPanelProps) {
  return (
    <Sheet>
      <SheetTrigger asChild>
        <Button variant="outline" size="default" data-testid="button-review-wrong">
          <AlertCircle className="w-4 h-4 mr-2" />
          答錯題目 ({wrongAnswers.length})
        </Button>
      </SheetTrigger>
      <SheetContent className="w-full sm:max-w-md overflow-y-auto">
        <SheetHeader>
          <SheetTitle>答錯的題目</SheetTitle>
          <SheetDescription>
            檢視所有標記為答錯的單字卡，點擊可以重新學習
          </SheetDescription>
        </SheetHeader>

        <div className="mt-6 space-y-4">
          {wrongAnswers.length === 0 ? (
            <Card>
              <CardContent className="p-8 text-center">
                <p className="text-muted-foreground">
                  太棒了！目前沒有答錯的題目
                </p>
              </CardContent>
            </Card>
          ) : (
            <>
              {wrongAnswers.map((item) => (
                <Card
                  key={item.id}
                  className="hover-elevate active-elevate-2 cursor-pointer"
                  onClick={() => onReview(item.flashcard.id)}
                  data-testid={`card-wrong-${item.flashcard.id}`}
                >
                  <CardContent className="p-4">
                    <div className="space-y-2">
                      <p className="font-semibold text-foreground">
                        {item.flashcard.word}
                      </p>
                      <p className="text-sm text-muted-foreground">
                        {item.flashcard.answer}
                      </p>
                    </div>
                  </CardContent>
                </Card>
              ))}

              <Button
                variant="destructive"
                onClick={onClearAll}
                className="w-full"
                data-testid="button-clear-all-wrong"
              >
                <Trash2 className="w-4 h-4 mr-2" />
                清除所有記錄
              </Button>
            </>
          )}
        </div>
      </SheetContent>
    </Sheet>
  );
}
