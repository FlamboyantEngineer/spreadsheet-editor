/** Number of magnitude digits in a serialized integer, excluding its sign. */
export const integerDigitCount = (integer: string): number =>
  integer.startsWith('-') ? integer.length - 1 : integer.length;
