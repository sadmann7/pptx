import type * as React from "react";

import { linearTiming, TransitionSeries } from "@remotion/transitions";
import { fade } from "@remotion/transitions/fade";
import { AbsoluteFill } from "remotion";

import { CompositionScene } from "@/components/scenes/composition-scene";
import { CtaScene } from "@/components/scenes/cta-scene";
import { DemoScene } from "@/components/scenes/demo-scene";
import { FeaturesScene } from "@/components/scenes/features-scene";
import { ShowcaseScene } from "@/components/scenes/showcase-scene";
import { TitleScene } from "@/components/scenes/title-scene";
import {
  COMPOSITION_DURATION,
  CTA_DURATION,
  DEMO_DURATION,
  FEATURES_DURATION,
  HANDOFF_FRAMES,
  SPOTLIGHTS_TOTAL,
  TITLE_DURATION,
} from "@/lib/constants";
import { fontVars, geistSans } from "@/lib/fonts";
import { FADE_DURATION } from "@/lib/timing";

const fadeTiming = linearTiming({ durationInFrames: FADE_DURATION });
const handoffTiming = linearTiming({ durationInFrames: HANDOFF_FRAMES });

function getIsHandoff(
  from: React.Key | null | undefined,
  to: React.Key | null,
) {
  return (
    (from === "showcase" && to === "composition") ||
    (from === "composition" && to === "demo")
  );
}

export function Launch() {
  const scenes = [
    <TransitionSeries.Sequence key="title" durationInFrames={TITLE_DURATION}>
      <TitleScene />
    </TransitionSeries.Sequence>,
    <TransitionSeries.Sequence
      key="showcase"
      durationInFrames={SPOTLIGHTS_TOTAL}
    >
      <ShowcaseScene />
    </TransitionSeries.Sequence>,
    <TransitionSeries.Sequence
      key="composition"
      durationInFrames={COMPOSITION_DURATION}
    >
      <CompositionScene />
    </TransitionSeries.Sequence>,
    <TransitionSeries.Sequence key="demo" durationInFrames={DEMO_DURATION}>
      <DemoScene />
    </TransitionSeries.Sequence>,
    <TransitionSeries.Sequence
      key="features"
      durationInFrames={FEATURES_DURATION}
    >
      <FeaturesScene />
    </TransitionSeries.Sequence>,
    <TransitionSeries.Sequence key="cta" durationInFrames={CTA_DURATION}>
      <CtaScene />
    </TransitionSeries.Sequence>,
  ];

  return (
    <AbsoluteFill style={{ ...fontVars, fontFamily: geistSans }}>
      <TransitionSeries>
        {scenes.flatMap((scene, index) => {
          if (index === 0) return [scene];
          const handoff = getIsHandoff(scenes[index - 1]?.key, scene.key);

          return [
            handoff ? (
              <TransitionSeries.Transition
                key={`cut-${index}`}
                presentation={{
                  component: ({
                    presentationDirection,
                    passedProps,
                    ...props
                  }) => (
                    <AbsoluteFill
                      style={{
                        zIndex:
                          presentationDirection === "exiting"
                            ? passedProps.layer
                            : 0,
                      }}
                      {...props}
                    />
                  ),
                  props: { layer: scenes.length - index },
                }}
                timing={handoffTiming}
              />
            ) : (
              <TransitionSeries.Transition
                key={`cut-${index}`}
                presentation={fade()}
                timing={fadeTiming}
              />
            ),
            scene,
          ];
        })}
      </TransitionSeries>
    </AbsoluteFill>
  );
}
