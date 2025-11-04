import { useState, useImperativeHandle, forwardRef, useEffect } from "react";
import { motion } from "framer-motion";
import { Card } from "@/components/ui/card";
import { type Flashcard } from "@shared/schema";

interface FlashCardProps {
  flashcard: Flashcard;
  showHint?: boolean;
}

export interface FlashCardRef {
  resetFlip: () => void;
}

export const FlashCard = forwardRef<FlashCardRef, FlashCardProps>(
  ({ flashcard, showHint = false }, ref) => {
    const [isFlipped, setIsFlipped] = useState(false);

    // Reset flip state when flashcard changes
    useEffect(() => {
      setIsFlipped(false);
    }, [flashcard.id]);

    useImperativeHandle(ref, () => ({
      resetFlip: () => {
        setIsFlipped(false);
      },
    }));

    const handleFlip = () => {
      setIsFlipped(!isFlipped);
    };

    return (
      <div className="perspective-1000 w-full max-w-2xl mx-auto">
        <motion.div
          className="relative w-full cursor-pointer"
          style={{
            transformStyle: "preserve-3d",
            minHeight: "384px",
          }}
          animate={{ rotateY: isFlipped ? 180 : 0 }}
          transition={{ duration: 0.5, ease: "easeInOut" }}
          onClick={handleFlip}
        >
          <Card
            className="absolute inset-0 flex flex-col items-center justify-center p-12 backface-hidden shadow-xl"
            style={{
              backfaceVisibility: "hidden",
              WebkitBackfaceVisibility: "hidden",
            }}
            data-testid="card-front"
          >
            <div className="text-center space-y-8">
              <h2 className="text-4xl md:text-5xl font-semibold text-foreground">
                {flashcard.word}
              </h2>
              {showHint && (
                <p className="text-sm text-muted-foreground">點擊卡片翻面</p>
              )}
            </div>
          </Card>

          <Card
            className="absolute inset-0 flex flex-col items-center justify-center p-12 backface-hidden shadow-xl"
            style={{
              backfaceVisibility: "hidden",
              WebkitBackfaceVisibility: "hidden",
              transform: "rotateY(180deg)",
            }}
            data-testid="card-back"
          >
            <div className="text-center">
              <h2 className="text-3xl md:text-4xl font-medium text-foreground">
                {flashcard.answer}
              </h2>
            </div>
          </Card>
        </motion.div>

        <style>{`
          .perspective-1000 {
            perspective: 1000px;
          }
          .backface-hidden {
            backface-visibility: hidden;
            -webkit-backface-visibility: hidden;
          }
        `}</style>
      </div>
    );
  }
);

FlashCard.displayName = "FlashCard";
