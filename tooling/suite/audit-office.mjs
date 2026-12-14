#!/usr/bin/env node
// Local read-only QA for any host. No data is uploaded or printed beyond counts.
import {inspectOfficeFile} from '../../packages/core/src/file-versions.mjs';
const paths=process.argv.slice(2);
if(!paths.length || paths.length>2)throw Error('Pass a saved Office file, optionally followed by a second version to compare.');
const [before,after]=await Promise.all(paths.map(inspectOfficeFile));
if(after && before.format!==after.format)throw Error('Both files must have the same Office format.');
const changes=after && Object.keys(before).filter(k=>before[k]!==after[k]).map(key=>({key,before:before[key],after:after[key]}));
console.log(JSON.stringify({before,after,changes},null,2));
