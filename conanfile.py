from conan import ConanFile
from conan.tools.cmake import CMakeToolchain, CMake, cmake_layout, CMakeDeps
from conan.tools.build import check_max_cppstd, check_min_cppstd


class xlsxwriter__Recipe(ConanFile):
    name = "xlsxwriterpp"
    version = "0.3.0-beta"
    package_type = "library"

    # Optional metadata
    license = "FreeBSD license"
    author = "Grégory Lerbret"
    url = "https://github.com/glerbret/xlsxwriterpp"
    description = "Xlsxwriter++ is a C++23 library for writing Excel XLSX files"
    topics = ("Excel", "XLSX")

    # Binary configuration
    settings = "os", "compiler", "build_type", "arch"
    options = {"shared": [True, False], "fPIC": [True, False]}
    default_options = {"shared": False, "fPIC": True}

    # Sources are located in the same place as this recipe, copy them to the recipe
    exports_sources = "CMakeLists.txt", "src/*", "include/*", "third_party/*"

    # Location of test package
    test_package_folder = "tests/package"

    def config_options(self):
        if self.settings.os == "Windows":
            self.options.rm_safe("fPIC")

    def configure(self):
        if self.options.shared:
            self.options.rm_safe("fPIC")

    def layout(self):
        cmake_layout(self)

    def generate(self):
        deps = CMakeDeps(self)
        deps.generate()
        tc = CMakeToolchain(self)
        tc.generate()

    def build(self):
        cmake = CMake(self)
        cmake.configure()
        cmake.build()

    def package(self):
        cmake = CMake(self)
        cmake.install()

    def validate(self):
        check_min_cppstd(self, "23")
        check_max_cppstd(self, "23")

    def requirements(self):
        self.requires("zlib/1.4")

    def package_info(self):
        self.cpp_info.libs = ["xlsxwriterpp"]
