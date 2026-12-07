import * as React from 'react'
import { IOfficeWordDiff } from '../../../models/diff'
import { OfficeDiffBlocks } from './office-diff-blocks'

interface IWordDiffViewProps {
  readonly diff: IOfficeWordDiff
  readonly changesOnly: boolean
}

/** Renders paragraph, heading, list, table and note diffs for a Word document */
export class WordDiffView extends React.Component<IWordDiffViewProps> {
  public render() {
    const { diff, changesOnly } = this.props

    const visibleSections = changesOnly
      ? diff.sections.filter(s => s.blocks.some(b => b.status !== 'unchanged'))
      : diff.sections

    if (visibleSections.length === 0) {
      return (
        <div className="office-diff-empty">
          No content differences were found in this Word document.
        </div>
      )
    }

    return (
      <div className="office-word-diff">
        {visibleSections.map(section => (
          <section key={section.title} className="office-word-section">
            <h4 className="office-section-title">{section.title}</h4>
            <OfficeDiffBlocks
              blocks={section.blocks}
              changesOnly={changesOnly}
              emptyMessage="This document section is empty."
            />
          </section>
        ))}
      </div>
    )
  }
}
