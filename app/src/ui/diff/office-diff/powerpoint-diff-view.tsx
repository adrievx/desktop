import * as React from 'react'
import classNames from 'classnames'
import {
  IOfficePowerPointDiff,
  IOfficePowerPointSlideDiff,
} from '../../../models/diff'
import { OfficeDiffBlocks } from './office-diff-blocks'

interface IPowerPointDiffViewProps {
  readonly diff: IOfficePowerPointDiff
  readonly changesOnly: boolean
}

function formatSlideNumber(slide: IOfficePowerPointSlideDiff): string {
  if (
    slide.oldSlideNumber !== undefined &&
    slide.newSlideNumber !== undefined &&
    slide.oldSlideNumber !== slide.newSlideNumber
  ) {
    return `Slide ${slide.oldSlideNumber} → ${slide.newSlideNumber}`
  }
  const num = slide.newSlideNumber ?? slide.oldSlideNumber
  return num !== undefined ? `Slide ${num}` : 'Slide'
}

function getStatusLabel(status: IOfficePowerPointSlideDiff['status']): string {
  switch (status) {
    case 'added':
      return 'Added'
    case 'removed':
      return 'Removed'
    case 'modified':
      return 'Modified'
    case 'unchanged':
      return 'Unchanged'
  }
}

/** Renders slide-by-slide and speaker-note diffs for a PowerPoint presentation. */
export class PowerPointDiffView extends React.Component<IPowerPointDiffViewProps> {
  public render() {
    const { diff, changesOnly } = this.props

    const visibleSlides = changesOnly
      ? diff.slides.filter(s => s.status !== 'unchanged')
      : diff.slides

    if (diff.slides.length === 0) {
      return (
        <div className="office-diff-empty">
          This presentation has no slides.
        </div>
      )
    }

    if (visibleSlides.length === 0) {
      return (
        <div className="office-diff-empty">
          No slide content changes found in this presentation.
        </div>
      )
    }

    return (
      <div className="office-powerpoint-diff">
        {visibleSlides.map((slide, idx) => (
          <div
            key={`${slide.oldSlideNumber ?? 'x'}-${
              slide.newSlideNumber ?? 'x'
            }-${idx}`}
            className={classNames(
              'office-slide-card',
              `status-${slide.status}`
            )}
          >
            <div className="office-slide-header">
              <span className="office-slide-number">
                {formatSlideNumber(slide)}
              </span>
              <span className="office-slide-title">{slide.title}</span>
              <span
                className={classNames(
                  'office-slide-status-badge',
                  `status-${slide.status}`
                )}
              >
                {getStatusLabel(slide.status)}
              </span>
            </div>
            <div className="office-slide-body">
              <OfficeDiffBlocks
                blocks={slide.blocks}
                changesOnly={false}
                emptyMessage="No text content on this slide."
              />
              {slide.notes.length > 0 && (
                <div className="office-slide-notes">
                  <div className="office-slide-notes-label">Speaker Notes</div>
                  <OfficeDiffBlocks blocks={slide.notes} changesOnly={false} />
                </div>
              )}
            </div>
          </div>
        ))}
      </div>
    )
  }
}
