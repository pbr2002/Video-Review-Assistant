#define PY_SSIZE_T_CLEAN
#include <Python.h>
#import <AppKit/AppKit.h>

#include <limits.h>
#include <mach-o/dyld.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <unistd.h>

#define PYTHON_HOME L"/opt/anaconda3/envs/video-review"

static PyObject *set_dock_icon(PyObject *self, PyObject *unused) {
    @autoreleasepool {
        NSBundle *bundle = [NSBundle mainBundle];
        NSString *name = [bundle objectForInfoDictionaryKey:@"CFBundleIconFile"];
        if (name == nil || NSApp == nil) {
            Py_RETURN_FALSE;
        }

        NSURL *url = [bundle.resourceURL URLByAppendingPathComponent:name];
        NSImage *icon = [[NSImage alloc] initWithContentsOfURL:url];
        if (icon == nil || !icon.isValid) {
            Py_RETURN_FALSE;
        }

        NSApp.applicationIconImage = icon;
        Py_RETURN_TRUE;
    }
}

static PyMethodDef macos_methods[] = {
    {"set_dock_icon", set_dock_icon, METH_NOARGS, "Apply the bundle icon to the running app."},
    {NULL, NULL, 0, NULL},
};

static struct PyModuleDef macos_module = {
    PyModuleDef_HEAD_INIT, "_video_review_macos", NULL, -1, macos_methods,
};

static PyObject *init_macos_module(void) {
    return PyModule_Create(&macos_module);
}

static int resource_paths(char *resources, size_t resources_size, char *script, size_t script_size) {
    char executable[PATH_MAX];
    uint32_t executable_size = sizeof(executable);

    if (_NSGetExecutablePath(executable, &executable_size) != 0) {
        return -1;
    }
    char resolved[PATH_MAX];
    if (realpath(executable, resolved) == NULL) {
        return -1;
    }

    char *last_separator = strrchr(resolved, '/');
    if (last_separator == NULL) {
        return -1;
    }
    *last_separator = '\0'; /* Contents/MacOS */
    last_separator = strrchr(resolved, '/');
    if (last_separator == NULL) {
        return -1;
    }
    *last_separator = '\0'; /* Contents */

    if (snprintf(resources, resources_size, "%s/Resources", resolved) >= (int)resources_size) {
        return -1;
    }
    if (snprintf(script, script_size, "%s/review_excel_gui.py", resources) >= (int)script_size) {
        return -1;
    }
    return 0;
}

int main(void) {
    char resources[PATH_MAX];
    char script_path[PATH_MAX];
    if (resource_paths(resources, sizeof(resources), script_path, sizeof(script_path)) != 0) {
        fprintf(stderr, "Unable to locate the application resources.\n");
        return 1;
    }

    if (access(script_path, R_OK) != 0) {
        fprintf(stderr, "Application script not found: %s\n", script_path);
        return 1;
    }

    if (PyImport_AppendInittab("_video_review_macos", init_macos_module) != 0) {
        fprintf(stderr, "Unable to register the macOS application module.\n");
        return 1;
    }
    Py_SetPythonHome(PYTHON_HOME);
    Py_Initialize();
    if (!Py_IsInitialized()) {
        fprintf(stderr, "Unable to start the Python runtime.\n");
        return 1;
    }

    PyObject *sys_path = PySys_GetObject("path");
    PyObject *resources_path = PyUnicode_DecodeFSDefault(resources);
    if (sys_path == NULL || resources_path == NULL || PyList_Insert(sys_path, 0, resources_path) != 0) {
        PyErr_Print();
        Py_XDECREF(resources_path);
        Py_Finalize();
        return 1;
    }
    Py_DECREF(resources_path);

    PyObject *runpy = PyImport_ImportModule("runpy");
    PyObject *run_path = runpy ? PyObject_GetAttrString(runpy, "run_path") : NULL;
    PyObject *script = PyUnicode_DecodeFSDefault(script_path);
    PyObject *args = script ? PyTuple_Pack(1, script) : NULL;
    PyObject *kwargs = Py_BuildValue("{s:s}", "run_name", "__main__");
    PyObject *result = NULL;

    if (run_path && args && kwargs) {
        result = PyObject_Call(run_path, args, kwargs);
    }
    if (result == NULL) {
        PyErr_Print();
    }

    Py_XDECREF(result);
    Py_XDECREF(kwargs);
    Py_XDECREF(args);
    Py_XDECREF(script);
    Py_XDECREF(run_path);
    Py_XDECREF(runpy);
    Py_Finalize();
    return result == NULL ? 1 : 0;
}
