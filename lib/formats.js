// Single source of truth for supported formats: upload whitelist, directory filtering, extraction dispatch and client accept derive from it.
import path from 'node:path'
export const FORMATS = [
  { ext: '.ppt', kind: 'ppt', method: 'ppt', mime: 'application/vnd.ms-powerpoint' }, { ext: '.pptx', kind: 'pptx', method: 'pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' },
  { ext: '.md', kind: 'text', method: 'md', mime: 'text/markdown' }, { ext: '.markdown', kind: 'text', method: 'md', mime: 'text/markdown' }, { ext: '.txt', kind: 'text', method: 'text', mime: 'text/plain' },
  { ext: '.docx', kind: 'docx', method: 'docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
]
export const SUPPORTED_EXTENSIONS = FORMATS.map(format => format.ext)
export const ACCEPT_ATTR = [...new Set([...SUPPORTED_EXTENSIONS, ...FORMATS.map(format => format.mime)])].join(',')
const BY_EXT = new Map(FORMATS.map(format => [format.ext, format]))
export const formatForName = name => BY_EXT.get(path.extname(String(name || '')).toLowerCase()) || null
export const isSupportedName = name => formatForName(name) !== null
export const unsupportedTypeMessage = () => `只支持上传 ${SUPPORTED_EXTENSIONS.join('、')} 格式的资料。`
