/*
 * Licensed to the Apache Software Foundation (ASF) under one
 * or more contributor license agreements. See the NOTICE file
 * distributed with this work for additional information
 * regarding copyright ownership. The ASF licenses this file
 * to you under the Apache License, Version 2.0 (the
 * "License"); you may not use this file except in compliance
 * with the License. You may obtain a copy of the License at
 *
 *   http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing,
 * software distributed under the License is distributed on an
 * "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY
 * KIND, either express or implied. See the License for the
 * specific language governing permissions and limitations
 * under the License.
 */

const toggle = document.querySelector('.menu-toggle')
const menu = document.getElementById('site-menu')
const dropdowns = [...menu.querySelectorAll('details')]

function setMenu(open) {
  toggle.setAttribute('aria-expanded', String(open))
  if (!open) dropdowns.forEach(dropdown => { dropdown.open = false })
}

toggle.hidden = false
toggle.addEventListener('click', () => setMenu(toggle.getAttribute('aria-expanded') === 'false'))

for (const dropdown of dropdowns) {
  dropdown.addEventListener('toggle', () => {
    if (dropdown.open) dropdowns.filter(other => other !== dropdown).forEach(other => { other.open = false })
  })
}

document.addEventListener('click', event => {
  dropdowns.filter(dropdown => !dropdown.contains(event.target)).forEach(dropdown => { dropdown.open = false })
})

document.querySelector('.site-header').addEventListener('keydown', event => {
  if (event.key !== 'Escape') return
  const dropdown = dropdowns.find(item => item.open && item.contains(event.target))
  if (dropdown) {
    dropdown.open = false
    dropdown.querySelector('summary').focus()
  } else if (getComputedStyle(toggle).display !== 'none' && toggle.getAttribute('aria-expanded') === 'true') {
    setMenu(false)
    toggle.focus()
  }
})
