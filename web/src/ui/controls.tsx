/**
 * Thin wrappers for the VB6 intrinsic controls (Frame, CommandButton, CheckBox, OptionButton,
 * TextBox), so every form renders them the same way. Captions use VB6 `&` access keys.
 */
import type { ButtonHTMLAttributes, ReactNode } from 'react'
import { useId } from 'react'

import { Caption, parseCaption } from './caption.tsx'

/** VB6 `Frame`: a captioned group box. */
export function Frame({
  caption,
  children,
  className,
}: {
  caption: string
  children: ReactNode
  className?: string
}) {
  return (
    <fieldset className={`frame${className ? ` ${className}` : ''}`}>
      <legend>
        <Caption caption={caption} />
      </legend>
      {children}
    </fieldset>
  )
}

interface CommandButtonProps extends Omit<ButtonHTMLAttributes<HTMLButtonElement>, 'children'> {
  caption: string
  /** VB6 `Default`: drawn bold (the button Enter would press). */
  isDefault?: boolean
  children?: ReactNode
}

/** VB6 `CommandButton`. `children`, if given, replaces the caption's rendering. */
export function CommandButton({
  caption,
  isDefault,
  className,
  children,
  ...rest
}: CommandButtonProps) {
  const { accessKey, text } = parseCaption(caption)
  return (
    <button
      type="button"
      className={`command-button${isDefault ? ' command-button--default' : ''}${className ? ` ${className}` : ''}`}
      accessKey={accessKey ?? undefined}
      aria-label={children ? undefined : text}
      {...rest}
    >
      {children ?? <Caption caption={caption} />}
    </button>
  )
}

interface CheckBoxProps {
  caption: string
  checked: boolean
  onChange: (checked: boolean) => void
  disabled?: boolean
  title?: string
  className?: string
}

/** VB6 `CheckBox`. */
export function CheckBox({
  caption,
  checked,
  onChange,
  disabled,
  title,
  className,
}: CheckBoxProps) {
  return (
    <label className={`check-box${className ? ` ${className}` : ''}`} title={title}>
      <input
        type="checkbox"
        checked={checked}
        disabled={disabled}
        onChange={(e) => onChange(e.target.checked)}
      />
      <span>
        <Caption caption={caption} />
      </span>
    </label>
  )
}

interface OptionButtonProps {
  caption: string
  name: string
  checked: boolean
  onSelect: () => void
  disabled?: boolean
  title?: string
  className?: string
}

/** VB6 `OptionButton` (a radio button; the group is its container in VB6, `name` here). */
export function OptionButton({
  caption,
  name,
  checked,
  onSelect,
  disabled,
  title,
  className,
}: OptionButtonProps) {
  return (
    <label className={`option-button${className ? ` ${className}` : ''}`} title={title}>
      <input
        type="radio"
        name={name}
        checked={checked}
        disabled={disabled}
        onChange={(e) => {
          if (e.target.checked) onSelect()
        }}
      />
      <span>
        <Caption caption={caption} />
      </span>
    </label>
  )
}

interface TextBoxProps {
  /** The VB6 label beside the box. */
  label: string
  value: string
  onChange: (value: string) => void
  disabled?: boolean
  className?: string
  /** Accessible name when it differs from the label. */
  ariaLabel?: string
}

/** VB6 `TextBox` with its `Label`. VB6 boxes hold text; forms convert it with `Val`. */
export function TextBox({ label, value, onChange, disabled, className, ariaLabel }: TextBoxProps) {
  const id = useId()
  return (
    <div className={`text-box${className ? ` ${className}` : ''}`}>
      <label htmlFor={id}>
        <Caption caption={label} />
      </label>
      <input
        id={id}
        type="text"
        value={value}
        disabled={disabled}
        aria-label={ariaLabel}
        onChange={(e) => onChange(e.target.value)}
      />
    </div>
  )
}
