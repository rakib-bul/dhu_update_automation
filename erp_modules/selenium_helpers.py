"""Selenium lookup and form interaction helpers."""

from __future__ import annotations

import time
from typing import Any

from selenium.common.exceptions import NoAlertPresentException, NoSuchElementException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select

BY = {"id": By.ID, "name": By.NAME, "css": By.CSS_SELECTOR,
      "xpath": By.XPATH, "text": By.LINK_TEXT}


def search(driver: Any, by: str, value: str, depth: int = 0) -> Any:
    elements = driver.find_elements(by, value)
    if elements:
        return elements[0]
    if depth >= 3:
        return None
    frames = driver.find_elements(By.CSS_SELECTOR, "iframe,frame")
    for index in range(len(frames)):
        try:
            driver.switch_to.frame(driver.find_elements(By.CSS_SELECTOR, "iframe,frame")[index])
            result = search(driver, by, value, depth + 1)
            if result:
                return result
            driver.switch_to.parent_frame()
        except WebDriverException:
            try:
                driver.switch_to.parent_frame()
            except WebDriverException:
                pass
    return None


def search_visible_in_frames(driver: Any, by: str, value: str, depth: int = 0) -> Any:
    if depth >= 3:
        return None
    frames = driver.find_elements(By.CSS_SELECTOR, "iframe,frame")
    for index in reversed(range(len(frames))):
        try:
            driver.switch_to.frame(driver.find_elements(By.CSS_SELECTOR, "iframe,frame")[index])
            result = search_visible_in_frames(driver, by, value, depth + 1)
            if result is not None:
                return result
            for element in driver.find_elements(by, value):
                if element.is_displayed():
                    return element
            driver.switch_to.parent_frame()
        except WebDriverException:
            try:
                driver.switch_to.parent_frame()
            except WebDriverException:
                pass
    return None


def locate(driver: Any, selector: dict[str, Any], timeout: float | None = None) -> Any:
    by = BY[selector["by"]]
    wait = timeout if timeout is not None else float(selector.get("timeout", 8))
    end = time.time() + wait
    while time.time() < end:
        driver.switch_to.default_content()
        if selector.get("popup"):
            element = search_visible_in_frames(driver, by, selector["value"])
            if element is not None:
                return element
            driver.switch_to.default_content()
        element = search(driver, by, selector["value"])
        if element is not None and (not selector.get("popup") or element.is_displayed()):
            return element
        time.sleep(0.3)
    raise NoSuchElementException(selector.get("on_missing") or f"{selector['by']}={selector['value']}")


def set_text(driver: Any, element: Any, value: str) -> None:
    try:
        element.clear()
        element.send_keys(value)
    except WebDriverException:
        driver.execute_script("arguments[0].value=arguments[1];", element, value)
    driver.execute_script(
        "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));"
        "arguments[0].dispatchEvent(new Event('blur',{bubbles:true}));", element
    )


def set_select(driver: Any, element: Any, value: str) -> None:
    select = Select(element)
    wanted = value.strip().lower()
    target = next((option for option in select.options if option.text.strip().lower() == wanted), None)
    if target is None:
        target = next((option for option in select.options if wanted in option.text.strip().lower()), None)
    if target is None:
        raise NoSuchElementException(f"Dropdown এ '{value}' পাওয়া যায়নি")
    select.select_by_visible_text(target.text)
    driver.execute_script("arguments[0].dispatchEvent(new Event('change',{bubbles:true}));", element)
    time.sleep(0.8)


def accept_alert(driver: Any) -> str:
    try:
        alert = driver.switch_to.alert
        text = alert.text
        alert.accept()
        return text
    except NoAlertPresentException:
        return ""

