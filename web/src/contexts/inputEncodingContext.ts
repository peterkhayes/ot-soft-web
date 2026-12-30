import { createContext, useContext } from 'react'

import type { InputEncoding } from '../types.ts'

/** Encoding of the loaded tableau file; downloads mirror it. UTF-8 when there is no file. */
export const DEFAULT_INPUT_ENCODING: InputEncoding = 'utf-8'

export const InputEncodingContext = createContext<InputEncoding>(DEFAULT_INPUT_ENCODING)
export const InputEncodingProvider = InputEncodingContext.Provider
export const useInputEncoding = () => useContext(InputEncodingContext)
