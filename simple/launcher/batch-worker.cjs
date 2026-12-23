'use strict'

const { serve } = require('./tool-worker.cjs')
const { runBatch } = require('./batch-service.cjs')

serve(runBatch)
