import { Errors, isError, type Scalar } from '../types';
import { scalarFn } from './helpers';
import type { FunctionRegistry } from './registry';

export function registerInfo(reg: FunctionRegistry): void {
  const is = (name: string, description: string, test: (v: Scalar) => boolean) =>
    reg.register(name, {
      category: 'information',
      description,
      signature: 'value',
      call: scalarFn(([v]) => test(v ?? null)),
    });

  is('ISBLANK', 'TRUE if the value refers to an empty cell.', (v) => v === null);
  is('ISNUMBER', 'TRUE if the value is a number.', (v) => typeof v === 'number');
  is('ISTEXT', 'TRUE if the value is text.', (v) => typeof v === 'string');
  is('ISNONTEXT', 'TRUE if the value is not text.', (v) => typeof v !== 'string');
  is('ISLOGICAL', 'TRUE if the value is a logical value.', (v) => typeof v === 'boolean');
  is('ISERROR', 'TRUE if the value is any error.', isError);
  is(
    'ISERR',
    'TRUE if the value is an error other than #N/A.',
    (v) => isError(v) && v !== Errors.NA,
  );
  is('ISNA', 'TRUE if the value is #N/A.', (v) => v === Errors.NA);

  reg.register('NA', {
    category: 'information',
    description: 'Returns the #N/A error.',
    signature: '',
    call: () => Errors.NA,
  });
}
