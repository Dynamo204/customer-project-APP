import { useEffect, useId, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import type { WorkforcePerson } from '../../services/projectService'
import '../../pages/CustomerProjectCreation.css'

type WorkforcePickerProps = {
  workforce: WorkforcePerson[]
  projectManager?: boolean
  onSelect: (person: WorkforcePerson) => void
  onClose: () => void
}

export function WorkforcePicker({ workforce, projectManager = false, onSelect, onClose }: WorkforcePickerProps) {
  const titleId = useId()
  const dialogRef = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const dialog = dialogRef.current
    dialog?.showModal()
    return () => dialog?.close()
  }, [])
  const [search, setSearch] = useState('')
  const keyword = search.trim().toLowerCase()
  const searchLabel = 'Search by name, employee ID, BU, or SBU'
  const matches = workforce
    .map((person, index) => ({ person, index }))
    .filter(({ person }) => {
      const fields = projectManager
        ? [person.personFullName || person.person, person.personExternalId, person.buName, person.sbuName]
        : [person.person, person.personFullName, person.personExternalId, person.defaultEmailAddress, person.buName, person.sbuName]
      return !keyword || fields.some(value => value?.toLowerCase().includes(keyword))
    })

  return createPortal(
    <dialog
      ref={dialogRef}
      className="workforce-modal workforce-picker-dialog"
      aria-labelledby={titleId}
      onCancel={event => {
        event.preventDefault()
        onClose()
      }}
    >
      <div className="workforce-modal-header">
        <h3 id={titleId}>{projectManager ? 'Select Project Manager' : 'Select Business Partner'}</h3>
        <button type="button" className="text-button" onClick={onClose}>Close</button>
      </div>
      <input
        autoFocus
        className="workforce-search"
        aria-label={searchLabel}
        placeholder={searchLabel}
        value={search}
        onChange={event => setSearch(event.target.value)}
      />
      <div className="workforce-list">
        <div className="workforce-list-header" aria-hidden="true">
          <span>Name</span>
          <span>Employee ID</span>
          <span>BU Name</span>
          <span>SBU Name</span>
        </div>
        {matches.map(({ person, index }) => (
          <button key={index} type="button" className="workforce-item" onClick={() => onSelect(person)}>
            <strong>{person.personFullName || person.person}</strong>
            <span>{person.personExternalId || '-'}</span>
            <span className="workforce-bu-name" title={person.buName}>{person.buName || '—'}</span>
            <span title={person.sbuName}>{person.sbuName || '—'}</span>
          </button>
        ))}
        {!matches.length && <div className="workforce-empty">No workforce records found.</div>}
      </div>
    </dialog>,
    document.body,
  )
}
