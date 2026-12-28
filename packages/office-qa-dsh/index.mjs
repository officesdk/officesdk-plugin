import {homedir} from 'node:os';
import {join} from 'node:path';
import {defineTool} from '@deepseek-ai/dsh-tools';
import {registerQA} from './register.mjs';

export const name='officesdk-qa';
export const inject=['skills','tools','shimoPreview'];
export function apply(ctx) {
  if(process.env.DSH_HOME===join(homedir(),'.dsh-officesdk-test'))registerQA(ctx,defineTool);
}
