import * as yup from 'yup'

/**
 * Yup validation schema for ModelQuery.
 * Uses a permissive object schema — cast() passes through any ModelQuery shape.
 */
export const modelQuerySchema = yup.object().shape({
  model: yup.string().nullable(),
  requestType: yup.number().nullable(),
  useDimensionRoles: yup.boolean().nullable(),
  timePerspective: yup.number().nullable(),
  timePerspectiveString: yup.string().nullable(),
  checkLID: yup.boolean().nullable(),
  adjustableRows: yup.boolean().nullable().default(false),
  adjustableColumns: yup.boolean().nullable().default(false),
  defaultRowCount: yup.number().nullable(),
  defaultColumnCount: yup.number().nullable(),
  axes: yup.array().nullable(),
  filters: yup.array().nullable(),
  variables: yup.array().nullable(),
}).noUnknown(false)
